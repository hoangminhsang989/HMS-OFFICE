"""Visual Toolbox Designer and Property Inspector for VBA ``UserForm`` modules."""

from __future__ import annotations

import copy
from typing import Any

from PySide6.QtCore import QPoint, QRect, QSignalBlocker, QSize, Qt, Signal
from PySide6.QtGui import QColor, QFont, QKeyEvent, QMouseEvent, QPainter, QPaintEvent, QPen
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from hms_excel.ui.theme import UI_FONT_FAMILY, UI_FONT_PT, get_palette

_TOOLBOX_ITEMS: tuple[tuple[str, str], ...] = (
    ("Pointer", "Pointer"),
    ("Label", "Label"),
    ("TextBox", "TextBox"),
    ("CommandButton", "CommandButton"),
    ("CheckBox", "CheckBox"),
    ("OptionButton", "OptionButton"),
    ("ComboBox", "ComboBox"),
    ("ListBox", "ListBox"),
    ("Frame", "Frame"),
    ("ToggleButton", "ToggleButton"),
    ("SpinButton", "SpinButton"),
    ("ScrollBar", "ScrollBar"),
)

_DEFAULT_DIMS: dict[str, tuple[int, int]] = {
    "label": (120, 22),
    "textbox": (150, 24),
    "commandbutton": (96, 28),
    "checkbox": (120, 22),
    "optionbutton": (120, 22),
    "combobox": (140, 24),
    "listbox": (150, 72),
    "frame": (220, 120),
    "togglebutton": (96, 28),
    "spinbutton": (28, 44),
    "scrollbar": (140, 20),
    "multipage": (260, 150),
    "tabstrip": (260, 150),
    "image": (120, 90),
    "refedit": (150, 24),
}

_GRID_STEP = 8
_FORM_ORIGIN_X = 16
_FORM_ORIGIN_Y = 36


def _snap(value: int, step: int = _GRID_STEP) -> int:
    return int(round(value / step) * step)


class _FormDesignCanvas(QWidget):
    """2D snap-grid design surface rendering and editing a ``UserForm`` layout."""

    def __init__(self, owner: VbaUserFormDesignerWidget) -> None:
        super().__init__(owner)
        self._owner = owner
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self._drag_mode: str | None = None  # "move" | "resize_ctrl" | "resize_form"
        self._drag_start = QPoint()
        self._drag_orig_rect = QRect()
        self._drag_dirty = False
        self.setMinimumSize(520, 380)

    def sizeHint(self) -> QSize:
        spec = self._owner._spec
        fw = max(240, int(spec.get("width") or 340))
        fh = max(160, int(spec.get("height") or 220))
        return QSize(fw + 80, fh + 80)

    def _form_rect(self) -> QRect:
        spec = self._owner._spec
        fw = max(180, int(spec.get("width") or 340))
        fh = max(120, int(spec.get("height") or 220))
        return QRect(_FORM_ORIGIN_X, _FORM_ORIGIN_Y, fw, fh)

    def _control_canvas_rect(self, ctrl: dict[str, Any]) -> QRect:
        ox, oy = _FORM_ORIGIN_X, _FORM_ORIGIN_Y
        parent_name = str(ctrl.get("parent") or "").strip().lower()
        if parent_name:
            for cand in self._owner._controls_list():
                if str(cand.get("name") or "").strip().lower() == parent_name:
                    ox += int(cand.get("left") or 0) + 4
                    oy += int(cand.get("top") or 0) + 16
                    break
        return QRect(
            ox + int(ctrl.get("left") or 0),
            oy + int(ctrl.get("top") or 0),
            max(24, int(ctrl.get("width") or 100)),
            max(18, int(ctrl.get("height") or 24)),
        )

    def _hit_control(self, pos: QPoint) -> dict[str, Any] | None:
        ctrls = self._owner._controls_list()
        # Check non-containers first in reverse draw order, then Frames/MultiPages.
        ordered = [
            c for c in reversed(ctrls) if str(c.get("kind") or "").lower() not in ("frame", "multipage")
        ] + [
            c for c in reversed(ctrls) if str(c.get("kind") or "").lower() in ("frame", "multipage")
        ]
        for ctrl in ordered:
            if self._control_canvas_rect(ctrl).contains(pos):
                return ctrl
        return None

    def _bottom_right_grip(self, rect: QRect) -> QRect:
        return QRect(rect.right() - 7, rect.bottom() - 7, 12, 12)

    def paintEvent(self, event: QPaintEvent) -> None:
        del event
        pal = get_palette()
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, False)
        painter.setFont(QFont(UI_FONT_FAMILY, max(8, UI_FONT_PT - 1)))

        bg = QColor("#E5E5E5") if not pal.is_dark else QColor("#252526")
        painter.fillRect(self.rect(), bg)

        frect = self._form_rect()
        title_rect = QRect(frect.left(), frect.top() - 24, frect.width(), 24)
        painter.fillRect(title_rect, QColor(pal.accent))
        painter.setPen(QColor("#FFFFFF"))
        painter.drawText(
            title_rect.adjusted(8, 0, -8, 0),
            Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
            str(self._owner._spec.get("caption") or self._owner._form_name),
        )

        form_bg = QColor("#F5F5F5") if not pal.is_dark else QColor(pal.header_bg)
        painter.fillRect(frect, form_bg)

        # Dotted snap grid inside UserForm client area
        dot_pen = QPen(QColor("#B8B8B8") if not pal.is_dark else QColor("#555555"))
        painter.setPen(dot_pen)
        for gx in range(frect.left() + _GRID_STEP, frect.right(), _GRID_STEP):
            for gy in range(frect.top() + _GRID_STEP, frect.bottom(), _GRID_STEP):
                painter.drawPoint(gx, gy)

        painter.setPen(QPen(QColor(pal.control_border), 1))
        painter.drawRect(frect)

        ctrls = self._owner._controls_list()
        containers = [c for c in ctrls if str(c.get("kind") or "").lower() in ("frame", "multipage")]
        children = [c for c in ctrls if str(c.get("kind") or "").lower() not in ("frame", "multipage")]
        selected_key = (self._owner._selected_control or "").lower()

        for ctrl in containers + children:
            self._paint_control(painter, ctrl, selected_key, pal)

        # Form resize handle when form itself is selected
        if not selected_key:
            grip = self._bottom_right_grip(frect)
            painter.fillRect(grip, QColor("#FFFFFF"))
            painter.setPen(QPen(QColor(pal.accent), 1))
            painter.drawRect(grip)

    def _paint_control(self, painter: QPainter, ctrl: dict[str, Any], selected_key: str, pal: Any) -> None:
        r = self._control_canvas_rect(ctrl)
        kind = str(ctrl.get("kind") or "Label")
        kind_l = kind.lower()
        name = str(ctrl.get("name") or "")
        caption = str(ctrl.get("caption") or "")
        value = str(ctrl.get("value") or "")
        text_color = QColor(pal.cell_text) if bool(ctrl.get("enabled", True)) else QColor("#8A8886")

        if kind_l == "frame":
            painter.setPen(QPen(QColor("#8A8886"), 1))
            painter.drawRect(r.adjusted(0, 6, 0, 0))
            painter.fillRect(QRect(r.left() + 8, r.top(), min(140, max(30, r.width() - 16)), 14), QColor("#F5F5F5") if not pal.is_dark else QColor(pal.header_bg))
            painter.setPen(text_color)
            painter.drawText(r.adjusted(10, 0, -6, 0), Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft, caption or name)
        elif kind_l in ("commandbutton", "togglebutton"):
            painter.fillRect(r, QColor("#E1DFDD") if not pal.is_dark else QColor(pal.control_bg))
            painter.setPen(QPen(QColor("#8A8886"), 1))
            painter.drawRect(r)
            painter.setPen(text_color)
            painter.drawText(r, Qt.AlignmentFlag.AlignCenter, caption or name)
        elif kind_l in ("textbox", "refedit", "listbox"):
            painter.fillRect(r, QColor("#FFFFFF") if not pal.is_dark else QColor(pal.control_bg))
            painter.setPen(QPen(QColor("#605E5C"), 1))
            painter.drawRect(r)
            painter.setPen(text_color)
            txt = value or ("; ".join(ctrl.get("items") or []) if kind_l == "listbox" else "")
            painter.drawText(r.adjusted(4, 2, -4, -2), Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft, txt)
        elif kind_l == "combobox":
            painter.fillRect(r, QColor("#FFFFFF") if not pal.is_dark else QColor(pal.control_bg))
            painter.setPen(QPen(QColor("#605E5C"), 1))
            painter.drawRect(r)
            btn_w = min(18, r.width() // 3)
            btn_r = QRect(r.right() - btn_w, r.top(), btn_w, r.height())
            painter.fillRect(btn_r, QColor("#E1DFDD"))
            painter.drawRect(btn_r)
            painter.setPen(text_color)
            painter.drawText(btn_r, Qt.AlignmentFlag.AlignCenter, "v")
            painter.drawText(r.adjusted(4, 0, -btn_w - 2, 0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, value)
        elif kind_l in ("checkbox", "optionbutton"):
            painter.setPen(text_color)
            box = QRect(r.left() + 2, r.top() + max(0, (r.height() - 12) // 2), 12, 12)
            if kind_l == "checkbox":
                painter.drawRect(box)
            else:
                painter.drawEllipse(box)
            painter.drawText(r.adjusted(18, 0, -2, 0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, caption or name)
        elif kind_l == "spinbutton":
            painter.fillRect(r, QColor("#E1DFDD"))
            painter.setPen(QPen(QColor("#605E5C"), 1))
            painter.drawRect(r)
            painter.drawLine(r.left(), r.center().y(), r.right(), r.center().y())
            painter.setPen(text_color)
            painter.drawText(QRect(r.left(), r.top(), r.width(), r.height() // 2), Qt.AlignmentFlag.AlignCenter, "^")
            painter.drawText(QRect(r.left(), r.center().y(), r.width(), r.height() // 2), Qt.AlignmentFlag.AlignCenter, "v")
        elif kind_l == "scrollbar":
            painter.fillRect(r, QColor("#D2D0CE"))
            painter.setPen(QPen(QColor("#605E5C"), 1))
            painter.drawRect(r)
            thumb = r.adjusted(4, 3, -4, -3)
            painter.fillRect(QRect(thumb.left(), thumb.top(), max(12, thumb.width() // 3), max(8, thumb.height())), QColor("#FFFFFF"))
        else:
            painter.setPen(text_color)
            painter.drawText(r.adjusted(2, 0, -2, 0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, caption or value or name)

        if name.lower() == selected_key:
            sel_pen = QPen(QColor(pal.accent), 2, Qt.PenStyle.DashLine)
            painter.setPen(sel_pen)
            painter.drawRect(r.adjusted(-2, -2, 2, 2))
            painter.setPen(QPen(QColor(pal.accent), 1, Qt.PenStyle.SolidLine))
            for hx, hy in (
                (r.left() - 3, r.top() - 3),
                (r.center().x() - 3, r.top() - 3),
                (r.right() - 2, r.top() - 3),
                (r.left() - 3, r.center().y() - 3),
                (r.right() - 2, r.center().y() - 3),
                (r.left() - 3, r.bottom() - 2),
                (r.center().x() - 3, r.bottom() - 2),
                (r.right() - 2, r.bottom() - 2),
            ):
                painter.fillRect(hx, hy, 6, 6, QColor("#FFFFFF"))
                painter.drawRect(hx, hy, 6, 6)

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if event.button() != Qt.MouseButton.LeftButton:
            super().mousePressEvent(event)
            return
        self.setFocus()
        pos = event.position().toPoint()
        active_tool = self._owner.active_tool
        if active_tool != "Pointer":
            frect = self._form_rect()
            rel_x = max(4, _snap(pos.x() - frect.left()))
            rel_y = max(4, _snap(pos.y() - frect.top()))
            parent_name: str | None = None
            for ctrl in self._owner._controls_list():
                if str(ctrl.get("kind") or "").lower() == "frame":
                    fr = self._control_canvas_rect(ctrl)
                    if fr.contains(pos):
                        parent_name = str(ctrl.get("name") or "")
                        rel_x = max(4, _snap(pos.x() - fr.left() - 4))
                        rel_y = max(4, _snap(pos.y() - fr.top() - 16))
                        break
            self._owner.add_control(
                active_tool,
                left=rel_x,
                top=rel_y,
                parent=parent_name,
            )
            self._owner.select_tool("Pointer")
            self.update()
            return

        sel_ctrl = self._owner._current_control_dict()
        if sel_ctrl is not None:
            srect = self._control_canvas_rect(sel_ctrl)
            if self._bottom_right_grip(srect).contains(pos):
                self._drag_mode = "resize_ctrl"
                self._drag_start = pos
                self._drag_orig_rect = QRect(
                    int(sel_ctrl.get("left") or 0),
                    int(sel_ctrl.get("top") or 0),
                    max(24, int(sel_ctrl.get("width") or 100)),
                    max(18, int(sel_ctrl.get("height") or 24)),
                )
                self._drag_dirty = False
                return

        hit = self._hit_control(pos)
        if hit is not None:
            self._owner.select_control(str(hit.get("name") or ""))
            self._drag_mode = "move"
            self._drag_start = pos
            self._drag_orig_rect = QRect(
                int(hit.get("left") or 0),
                int(hit.get("top") or 0),
                max(24, int(hit.get("width") or 100)),
                max(18, int(hit.get("height") or 24)),
            )
            self._drag_dirty = False
            self.update()
            return

        self._owner.select_control(None)
        frect = self._form_rect()
        if self._bottom_right_grip(frect).contains(pos):
            self._drag_mode = "resize_form"
            self._drag_start = pos
            self._drag_orig_rect = QRect(0, 0, frect.width(), frect.height())
            self._drag_dirty = False
        self.update()

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        pos = event.position().toPoint()
        if self._drag_mode is None:
            sel = self._owner._current_control_dict()
            if sel is not None and self._bottom_right_grip(self._control_canvas_rect(sel)).contains(pos):
                self.setCursor(Qt.CursorShape.SizeFDiagCursor)
            elif sel is None and self._bottom_right_grip(self._form_rect()).contains(pos):
                self.setCursor(Qt.CursorShape.SizeFDiagCursor)
            else:
                self.setCursor(Qt.CursorShape.ArrowCursor)
            super().mouseMoveEvent(event)
            return

        delta = pos - self._drag_start
        dx = _snap(delta.x())
        dy = _snap(delta.y())
        if self._drag_mode == "move":
            ctrl = self._owner._current_control_dict()
            if ctrl is not None:
                ctrl["left"] = max(4, _snap(self._drag_orig_rect.x() + dx))
                ctrl["top"] = max(4, _snap(self._drag_orig_rect.y() + dy))
                self._drag_dirty = True
                self._owner._refresh_property_fields()
                self.update()
        elif self._drag_mode == "resize_ctrl":
            ctrl = self._owner._current_control_dict()
            if ctrl is not None:
                ctrl["width"] = max(24, _snap(self._drag_orig_rect.width() + dx))
                ctrl["height"] = max(18, _snap(self._drag_orig_rect.height() + dy))
                self._drag_dirty = True
                self._owner._refresh_property_fields()
                self.update()
        elif self._drag_mode == "resize_form":
            self._owner._spec["width"] = max(180, _snap(self._drag_orig_rect.width() + dx))
            self._owner._spec["height"] = max(120, _snap(self._drag_orig_rect.height() + dy))
            self._drag_dirty = True
            self._owner._refresh_property_fields()
            self.updateGeometry()
            self.update()

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton and self._drag_mode is not None:
            dirty = self._drag_dirty
            self._drag_mode = None
            self._drag_dirty = False
            if dirty:
                self._owner._emit_spec_changed()
            return
        super().mouseReleaseEvent(event)

    def mouseDoubleClickEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            hit = self._hit_control(event.position().toPoint())
            if hit is not None:
                self._owner.select_control(str(hit.get("name") or ""))
                self._owner.edit_code_requested.emit(
                    str(hit.get("name") or ""),
                    str(hit.get("kind") or "Label"),
                )
                return
        super().mouseDoubleClickEvent(event)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.key() in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace):
            if self._owner.delete_selected_control():
                return
        super().keyPressEvent(event)


class VbaUserFormDesignerWidget(QWidget):
    """3-pane MSForms Visual Designer (Toolbox, Grid Canvas, Property Inspector)."""

    spec_changed = Signal(dict)
    edit_code_requested = Signal(str, str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._form_name = "UserForm1"
        self._spec: dict[str, Any] = {
            "name": "UserForm1",
            "caption": "UserForm1",
            "width": 340,
            "height": 220,
            "controls": [],
        }
        self._selected_control: str | None = None
        self.active_tool: str = "Pointer"
        self._updating_props = False

        root = QHBoxLayout(self)
        root.setContentsMargins(4, 4, 4, 4)
        root.setSpacing(6)

        splitter = QSplitter(Qt.Orientation.Horizontal, self)

        # Left Toolbox inside vertical QScrollArea
        tool_scroll = QScrollArea(splitter)
        tool_scroll.setWidgetResizable(True)
        tool_scroll.setMinimumWidth(144)
        tool_scroll.setMaximumWidth(175)
        tool_box = QGroupBox("Toolbox", tool_scroll)
        tool_lay = QVBoxLayout(tool_box)
        tool_lay.setSpacing(3)
        self._tool_group = QButtonGroup(self)
        self._tool_group.setExclusive(True)
        self.toolbox_buttons: dict[str, QPushButton] = {}
        for kind, label in _TOOLBOX_ITEMS:
            btn = QPushButton(label, tool_box)
            btn.setCheckable(True)
            btn.setChecked(kind == "Pointer")
            btn.clicked.connect(lambda _c=False, k=kind: self.select_tool(k))
            self._tool_group.addButton(btn)
            tool_lay.addWidget(btn)
            self.toolbox_buttons[kind] = btn
        tool_lay.addStretch(1)
        tool_scroll.setWidget(tool_box)

        # Center Design Canvas inside ScrollArea
        scroll = QScrollArea(splitter)
        scroll.setWidgetResizable(True)
        self.canvas = _FormDesignCanvas(self)
        scroll.setWidget(self.canvas)

        # Right Property Inspector inside vertical QScrollArea
        prop_scroll = QScrollArea(splitter)
        prop_scroll.setWidgetResizable(True)
        prop_scroll.setMinimumWidth(240)
        prop_scroll.setMaximumWidth(300)
        prop_box = QGroupBox("Properties", prop_scroll)
        prop_root = QVBoxLayout(prop_box)
        prop_form = QFormLayout()
        prop_form.setSpacing(4)

        self.target_label = QLabel("Form: UserForm1", prop_box)
        prop_root.addWidget(self.target_label)

        self.prop_name_edit = QLineEdit(prop_box)
        self.prop_caption_edit = QLineEdit(prop_box)
        self.prop_value_edit = QLineEdit(prop_box)

        self.prop_left_spin = QSpinBox(prop_box)
        self.prop_left_spin.setRange(0, 4000)
        self.prop_top_spin = QSpinBox(prop_box)
        self.prop_top_spin.setRange(0, 4000)
        self.prop_width_spin = QSpinBox(prop_box)
        self.prop_width_spin.setRange(16, 4000)
        self.prop_height_spin = QSpinBox(prop_box)
        self.prop_height_spin.setRange(14, 4000)

        self.prop_enabled_chk = QCheckBox("Enabled", prop_box)
        self.prop_visible_chk = QCheckBox("Visible", prop_box)
        self.prop_min_spin = QSpinBox(prop_box)
        self.prop_min_spin.setRange(-100000, 100000)
        self.prop_max_spin = QSpinBox(prop_box)
        self.prop_max_spin.setRange(-100000, 100000)
        self.prop_items_edit = QLineEdit(prop_box)
        self.prop_items_edit.setPlaceholderText("Item1;Item2;Item3")

        prop_form.addRow("Name:", self.prop_name_edit)
        prop_form.addRow("Caption:", self.prop_caption_edit)
        prop_form.addRow("Value:", self.prop_value_edit)
        prop_form.addRow("Left:", self.prop_left_spin)
        prop_form.addRow("Top:", self.prop_top_spin)
        prop_form.addRow("Width:", self.prop_width_spin)
        prop_form.addRow("Height:", self.prop_height_spin)
        prop_form.addRow("", self.prop_enabled_chk)
        prop_form.addRow("", self.prop_visible_chk)
        prop_form.addRow("Min:", self.prop_min_spin)
        prop_form.addRow("Max:", self.prop_max_spin)
        prop_form.addRow("Items:", self.prop_items_edit)
        prop_root.addLayout(prop_form)

        btn_row = QHBoxLayout()
        self.edit_code_btn = QPushButton("Edit Code", prop_box)
        self.delete_ctrl_btn = QPushButton("Delete Control", prop_box)
        btn_row.addWidget(self.edit_code_btn)
        btn_row.addWidget(self.delete_ctrl_btn)
        prop_root.addLayout(btn_row)
        prop_root.addStretch(1)
        prop_scroll.setWidget(prop_box)

        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 1)
        splitter.setStretchFactor(2, 0)
        root.addWidget(splitter, 1)

        # Property edit connections
        self.prop_name_edit.editingFinished.connect(self._on_prop_edited)
        self.prop_caption_edit.editingFinished.connect(self._on_prop_edited)
        self.prop_value_edit.editingFinished.connect(self._on_prop_edited)
        self.prop_left_spin.valueChanged.connect(lambda _v: self._on_prop_edited())
        self.prop_top_spin.valueChanged.connect(lambda _v: self._on_prop_edited())
        self.prop_width_spin.valueChanged.connect(lambda _v: self._on_prop_edited())
        self.prop_height_spin.valueChanged.connect(lambda _v: self._on_prop_edited())
        self.prop_enabled_chk.toggled.connect(lambda _v: self._on_prop_edited())
        self.prop_visible_chk.toggled.connect(lambda _v: self._on_prop_edited())
        self.prop_min_spin.valueChanged.connect(lambda _v: self._on_prop_edited())
        self.prop_max_spin.valueChanged.connect(lambda _v: self._on_prop_edited())
        self.prop_items_edit.editingFinished.connect(self._on_prop_edited)
        self.edit_code_btn.clicked.connect(self._on_edit_code_clicked)
        self.delete_ctrl_btn.clicked.connect(self.delete_selected_control)

        self._refresh_property_fields()

    def _controls_list(self) -> list[dict[str, Any]]:
        ctrls = self._spec.setdefault("controls", [])
        if not isinstance(ctrls, list):
            ctrls = []
            self._spec["controls"] = ctrls
        return ctrls

    def _current_control_dict(self) -> dict[str, Any] | None:
        if not self._selected_control:
            return None
        key = self._selected_control.lower()
        for ctrl in self._controls_list():
            if str(ctrl.get("name") or "").lower() == key:
                return ctrl
        return None

    def load_spec(self, form_name: str, spec: dict[str, Any] | None) -> None:
        """Load a ``UserForm`` specification into the visual designer without emitting ``spec_changed``."""
        raw = copy.deepcopy(spec) if isinstance(spec, dict) else {}
        self._form_name = str(raw.get("name") or form_name or "UserForm1")
        self._spec = {
            "name": self._form_name,
            "caption": str(raw.get("caption") or self._form_name),
            "width": max(180, int(raw.get("width") or 340)),
            "height": max(120, int(raw.get("height") or 220)),
            "controls": [dict(c) for c in (raw.get("controls") or []) if isinstance(c, dict)],
        }
        if self._current_control_dict() is None:
            self._selected_control = None
        self._refresh_property_fields()
        self.canvas.updateGeometry()
        self.canvas.update()

    def current_spec(self) -> dict[str, Any]:
        return copy.deepcopy(self._spec)

    def select_tool(self, kind: str) -> None:
        """Activate a Toolbox control tool (or ``Pointer``)."""
        if kind not in self.toolbox_buttons:
            return
        self.active_tool = kind
        btn = self.toolbox_buttons[kind]
        with QSignalBlocker(btn):
            btn.setChecked(True)

    def select_control(self, name: str | None) -> None:
        """Select a control by name (or ``None`` to inspect Form properties)."""
        self._selected_control = str(name) if name else None
        self._refresh_property_fields()
        self.canvas.update()

    def add_control(
        self,
        kind: str,
        *,
        name: str | None = None,
        left: int = 16,
        top: int = 16,
        width: int | None = None,
        height: int | None = None,
        parent: str | None = None,
        caption: str | None = None,
    ) -> dict[str, Any]:
        """Add a control of ``kind`` onto the UserForm canvas and emit ``spec_changed``."""
        kind_clean = next((k for k, _ in _TOOLBOX_ITEMS if k.lower() == kind.lower() and k != "Pointer"), None)
        if kind_clean is None:
            kind_clean = kind.strip() or "Label"
        ctrls = self._controls_list()
        existing_names = {str(c.get("name") or "").lower() for c in ctrls}
        if name and name.strip() and name.strip().lower() not in existing_names:
            ctrl_name = name.strip()
        else:
            prefix = kind_clean
            n = 1
            while f"{prefix}{n}".lower() in existing_names:
                n += 1
            ctrl_name = f"{prefix}{n}"
        def_w, def_h = _DEFAULT_DIMS.get(kind_clean.lower(), (120, 24))
        ctrl: dict[str, Any] = {
            "name": ctrl_name,
            "kind": kind_clean,
            "caption": caption if caption is not None else (
                ctrl_name
                if kind_clean.lower() in ("label", "commandbutton", "checkbox", "optionbutton", "togglebutton", "frame")
                else ""
            ),
            "value": "False" if kind_clean.lower() in ("checkbox", "optionbutton", "togglebutton") else "",
            "left": max(4, int(left)),
            "top": max(4, int(top)),
            "width": max(24, int(width if width is not None else def_w)),
            "height": max(18, int(height if height is not None else def_h)),
            "items": ["Item 1", "Item 2"] if kind_clean.lower() in ("combobox", "listbox") else [],
            "parent": parent,
            "page_index": None,
            "min_val": 0 if kind_clean.lower() in ("spinbutton", "scrollbar") else None,
            "max_val": 100 if kind_clean.lower() in ("spinbutton", "scrollbar") else None,
            "small_change": 1 if kind_clean.lower() in ("spinbutton", "scrollbar") else None,
            "large_change": 10 if kind_clean.lower() == "scrollbar" else None,
            "picture_path": "",
            "picture_data_b64": "",
            "picture_size_mode": 0,
            "enabled": True,
            "visible": True,
        }
        ctrls.append(ctrl)
        self._selected_control = ctrl_name
        self._refresh_property_fields()
        self.canvas.update()
        self._emit_spec_changed()
        return dict(ctrl)

    def delete_selected_control(self) -> bool:
        """Delete the currently selected control (and any nested children if a Frame)."""
        if not self._selected_control:
            return False
        key = self._selected_control.lower()
        ctrls = self._controls_list()
        kept = [
            c
            for c in ctrls
            if str(c.get("name") or "").lower() != key
            and str(c.get("parent") or "").lower() != key
        ]
        if len(kept) == len(ctrls):
            return False
        self._spec["controls"] = kept
        self._selected_control = None
        self._refresh_property_fields()
        self.canvas.update()
        self._emit_spec_changed()
        return True

    def _emit_spec_changed(self) -> None:
        self.spec_changed.emit(self.current_spec())

    def _refresh_property_fields(self) -> None:
        self._updating_props = True
        try:
            ctrl = self._current_control_dict()
            widgets = (
                self.prop_name_edit,
                self.prop_caption_edit,
                self.prop_value_edit,
                self.prop_left_spin,
                self.prop_top_spin,
                self.prop_width_spin,
                self.prop_height_spin,
                self.prop_enabled_chk,
                self.prop_visible_chk,
                self.prop_min_spin,
                self.prop_max_spin,
                self.prop_items_edit,
            )
            blockers = [QSignalBlocker(w) for w in widgets]
            if ctrl is None:
                self.target_label.setText(f"Form: {self._form_name}")
                self.prop_name_edit.setText(self._form_name)
                self.prop_name_edit.setReadOnly(True)
                self.prop_caption_edit.setText(str(self._spec.get("caption") or ""))
                self.prop_value_edit.setText("")
                self.prop_value_edit.setEnabled(False)
                self.prop_left_spin.setValue(0)
                self.prop_left_spin.setEnabled(False)
                self.prop_top_spin.setValue(0)
                self.prop_top_spin.setEnabled(False)
                self.prop_width_spin.setValue(max(180, int(self._spec.get("width") or 340)))
                self.prop_height_spin.setValue(max(120, int(self._spec.get("height") or 220)))
                self.prop_enabled_chk.setChecked(True)
                self.prop_enabled_chk.setEnabled(False)
                self.prop_visible_chk.setChecked(True)
                self.prop_visible_chk.setEnabled(False)
                self.prop_min_spin.setValue(0)
                self.prop_min_spin.setEnabled(False)
                self.prop_max_spin.setValue(100)
                self.prop_max_spin.setEnabled(False)
                self.prop_items_edit.setText("")
                self.prop_items_edit.setEnabled(False)
                self.delete_ctrl_btn.setEnabled(False)
                self.edit_code_btn.setEnabled(True)
            else:
                kind = str(ctrl.get("kind") or "Label")
                kind_l = kind.lower()
                self.target_label.setText(f"{ctrl.get('name')} [{kind}]")
                self.prop_name_edit.setText(str(ctrl.get("name") or ""))
                self.prop_name_edit.setReadOnly(False)
                self.prop_caption_edit.setText(str(ctrl.get("caption") or ""))
                self.prop_value_edit.setEnabled(True)
                self.prop_value_edit.setText(str(ctrl.get("value") or ""))
                self.prop_left_spin.setEnabled(True)
                self.prop_top_spin.setEnabled(True)
                self.prop_left_spin.setValue(int(ctrl.get("left") or 0))
                self.prop_top_spin.setValue(int(ctrl.get("top") or 0))
                self.prop_width_spin.setValue(max(24, int(ctrl.get("width") or 100)))
                self.prop_height_spin.setValue(max(18, int(ctrl.get("height") or 24)))
                self.prop_enabled_chk.setEnabled(True)
                self.prop_visible_chk.setEnabled(True)
                self.prop_enabled_chk.setChecked(bool(ctrl.get("enabled", True)))
                self.prop_visible_chk.setChecked(bool(ctrl.get("visible", True)))
                has_range = kind_l in ("spinbutton", "scrollbar")
                self.prop_min_spin.setEnabled(has_range)
                self.prop_max_spin.setEnabled(has_range)
                self.prop_min_spin.setValue(int(ctrl["min_val"]) if ctrl.get("min_val") is not None else 0)
                self.prop_max_spin.setValue(int(ctrl["max_val"]) if ctrl.get("max_val") is not None else 100)
                has_items = kind_l in ("combobox", "listbox", "tabstrip", "multipage")
                self.prop_items_edit.setEnabled(has_items)
                self.prop_items_edit.setText(";".join(str(x) for x in (ctrl.get("items") or [])))
                self.delete_ctrl_btn.setEnabled(True)
                self.edit_code_btn.setEnabled(True)
        finally:
            self._updating_props = False

    def _on_prop_edited(self) -> None:
        if self._updating_props:
            return
        ctrl = self._current_control_dict()
        if ctrl is None:
            self._spec["caption"] = self.prop_caption_edit.text()
            self._spec["width"] = max(180, self.prop_width_spin.value())
            self._spec["height"] = max(120, self.prop_height_spin.value())
        else:
            old_name = str(ctrl.get("name") or "")
            new_name = self.prop_name_edit.text().strip() or old_name
            if new_name.lower() != old_name.lower():
                dup = any(
                    str(c.get("name") or "").lower() == new_name.lower() and c is not ctrl
                    for c in self._controls_list()
                )
                if not dup:
                    for c in self._controls_list():
                        if str(c.get("parent") or "").lower() == old_name.lower():
                            c["parent"] = new_name
                    ctrl["name"] = new_name
                    self._selected_control = new_name
                else:
                    new_name = old_name
                    with QSignalBlocker(self.prop_name_edit):
                        self.prop_name_edit.setText(old_name)
            ctrl["caption"] = self.prop_caption_edit.text()
            ctrl["value"] = self.prop_value_edit.text()
            ctrl["left"] = self.prop_left_spin.value()
            ctrl["top"] = self.prop_top_spin.value()
            ctrl["width"] = max(24, self.prop_width_spin.value())
            ctrl["height"] = max(18, self.prop_height_spin.value())
            ctrl["enabled"] = self.prop_enabled_chk.isChecked()
            ctrl["visible"] = self.prop_visible_chk.isChecked()
            if self.prop_min_spin.isEnabled():
                ctrl["min_val"] = self.prop_min_spin.value()
                ctrl["max_val"] = max(ctrl["min_val"], self.prop_max_spin.value())
            if self.prop_items_edit.isEnabled():
                raw_items = [s.strip() for s in self.prop_items_edit.text().split(";") if s.strip()]
                ctrl["items"] = raw_items
            self.target_label.setText(f"{ctrl.get('name')} [{ctrl.get('kind', 'Label')}]")

        self.canvas.updateGeometry()
        self.canvas.update()
        self._emit_spec_changed()

    def _on_edit_code_clicked(self) -> None:
        ctrl = self._current_control_dict()
        if ctrl is None:
            self.edit_code_requested.emit("UserForm", "UserForm")
        else:
            self.edit_code_requested.emit(
                str(ctrl.get("name") or ""),
                str(ctrl.get("kind") or "Label"),
            )
