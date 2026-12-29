"""Interactive PySide6 runtime runner for VBA ``UserForm`` modules."""

from __future__ import annotations

import base64
from typing import TYPE_CHECKING, Any

from PySide6.QtCore import Qt, Signal
from hms_excel_core import VbaSecurityError
from PySide6.QtGui import QCloseEvent, QFont, QPixmap
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QPushButton,
    QRadioButton,
    QScrollBar,
    QSpinBox,
    QTabBar,
    QTabWidget,
    QToolButton,
    QWidget,
)

from hms_excel.ui.theme import UI_FONT_FAMILY, UI_FONT_PT, get_palette

if TYPE_CHECKING:
    from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.localize import OWN_TEXT


class _RefEditWidget(QWidget):
    """MSForms ``RefEdit`` composite widget: editable range box + selection picker button."""

    def __init__(
        self,
        initial_text: str,
        bridge: WorkbookBridge,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(2)
        self.line_edit = QLineEdit(initial_text, self)
        self.pick_button = QToolButton(self)
        self.pick_button.setText("...")
        self.pick_button.setToolTip("Use active worksheet selection")
        self.pick_button.setFixedWidth(22)
        self.pick_button.clicked.connect(self._pick_selection)
        layout.addWidget(self.line_edit, 1)
        layout.addWidget(self.pick_button)

    def _pick_selection(self) -> None:
        self.line_edit.setText(self._bridge.selection_reference_a1())

    def text(self) -> str:
        return self.line_edit.text()

    def setText(self, value: str) -> None:
        self.line_edit.setText(str(value))


def _coerce_bool(val: Any) -> bool:
    if isinstance(val, bool):
        return val
    text = str(val).strip().lower()
    if text in ("true", "1", "-1", "yes"):
        return True
    if text in ("false", "0", "", "no", "empty"):
        return False
    return bool(val)


def _coerce_int(val: Any, default: int = 0) -> int:
    try:
        return int(float(str(val).strip()))
    except (TypeError, ValueError):
        return default


_MAX_IMAGE_B64_CHARS = 6_000_000
_MAX_IMAGE_BYTES = 4 * 1024 * 1024


def _load_image_pixmap(ctrl: dict[str, Any]) -> QPixmap | None:
    """Decode embedded base64 picture data; workbook-supplied picture_path is never opened."""
    b64 = str(ctrl.get("picture_data_b64") or "").strip()
    if not b64 or len(b64) > _MAX_IMAGE_B64_CHARS:
        return None
    try:
        raw = base64.b64decode(b64, validate=False)
        if len(raw) > _MAX_IMAGE_BYTES:
            return None
        pm = QPixmap()
        if pm.loadFromData(raw):
            return pm
    except Exception:  # noqa: BLE001
        pass
    return None


class VbaUserFormDialog(QDialog):
    """Executes a VBA ``UserForm`` layout (all 15 MSForms controls) and lifecycle handlers."""

    error_occurred = Signal(str)

    def __init__(
        self,
        bridge: WorkbookBridge,
        form_name: str,
        spec: dict[str, Any] | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setProperty(OWN_TEXT, True)
        self._bridge = bridge
        self._form_name = form_name
        self._activated = False
        self._removed_controls: set[str] = set()
        self._just_built_controls: set[str] = set()
        self._last_values: dict[str, str] = {}
        if spec is None:
            for mod in bridge.list_vba_modules():
                if str(mod.get("name") or "").lower() == form_name.lower():
                    raw_spec = mod.get("userform_spec")
                    if isinstance(raw_spec, dict):
                        spec = raw_spec
                        break
            if spec is None:
                spec = {}
        self._spec = dict(spec)
        self._controls: dict[str, tuple[str, QWidget]] = {}
        self._control_specs: dict[str, dict[str, Any]] = {}
        self._runtime_meta: dict[str, dict[str, Any]] = {}
        self._last_error: str | None = None
        self._applying_values = False
        self._unloaded_by_code = False

        pal = get_palette()
        caption = str(spec.get("caption") or form_name or "UserForm")
        width = max(260, int(spec.get("width") or 360))
        height = max(180, int(spec.get("height") or 240))
        self.setWindowTitle(caption)
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setFixedSize(width, height)
        self.setStyleSheet(
            f"QDialog {{ background-color: {pal.header_bg}; color: {pal.cell_text}; }}"
        )

        controls_list = list(spec.get("controls") or [])
        containers = {"frame", "multipage"}

        # First create containers (Frame / MultiPage) and then children so parent hierarchy is valid.
        ordered = [
            c
            for c in controls_list
            if str(c.get("kind") or "").lower() in containers
        ] + [
            c
            for c in controls_list
            if str(c.get("kind") or "").lower() not in containers
        ]

        for ctrl in ordered:
            self._build_control(ctrl)

        self._run_lifecycle_proc("UserForm_Initialize")

    def _resolve_parent_widget(self, ctrl: dict[str, Any]) -> QWidget:
        parent_name = ctrl.get("parent")
        if isinstance(parent_name, str) and parent_name.strip():
            entry = self._controls.get(parent_name.strip().lower())
            if entry is not None:
                p_kind, p_widget = entry
                if isinstance(p_widget, QTabWidget):
                    raw_idx = ctrl.get("page_index")
                    idx = max(0, int(raw_idx) if raw_idx is not None else 0)
                    while p_widget.count() <= idx:
                        p_widget.addTab(QWidget(p_widget), f"Page{p_widget.count() + 1}")
                    page = p_widget.widget(idx)
                    if page is not None:
                        return page
                return p_widget
        return self

    def _build_control(self, ctrl: dict[str, Any]) -> None:
        cname = str(ctrl.get("name") or "")
        if not cname:
            return
        ck = cname.lower()
        if ck in self._controls:
            return
        kind = str(ctrl.get("kind") or "Label")
        kind_l = kind.lower()
        ccap = str(ctrl.get("caption") or "")
        cval = str(ctrl.get("value") or "")
        x = max(4, int(ctrl.get("left") or 8))
        y = max(4, int(ctrl.get("top") or 8))
        w = max(24, int(ctrl.get("width") or 100))
        h = max(18, int(ctrl.get("height") or 24))
        items = [str(it) for it in (ctrl.get("items") or [])]
        host_parent = self._resolve_parent_widget(ctrl)

        widget: QWidget
        if kind_l == "frame":
            grp = QGroupBox(ccap or cname, host_parent)
            widget = grp
        elif kind_l == "multipage":
            tw = QTabWidget(host_parent)
            page_labels = items or ["Page1", "Page2"]
            for plab in page_labels:
                tw.addTab(QWidget(tw), plab)
            tw.setCurrentIndex(max(0, min(tw.count() - 1, _coerce_int(cval, 0))) if tw.count() else -1)
            tw.currentChanged.connect(lambda _idx, n=cname: self._on_ui_control_changed(n))
            widget = tw
        elif kind_l == "tabstrip":
            tb = QTabBar(host_parent)
            tab_labels = items or ["Tab1", "Tab2"]
            for tlab in tab_labels:
                tb.addTab(tlab)
            if tb.count():
                tb.setCurrentIndex(max(0, min(tb.count() - 1, _coerce_int(cval, 0))))
            tb.currentChanged.connect(lambda _idx, n=cname: self._on_ui_control_changed(n))
            widget = tb
        elif kind_l == "textbox":
            le = QLineEdit(cval, host_parent)
            le.textChanged.connect(lambda _txt, n=cname: self._on_ui_control_changed(n))
            widget = le
        elif kind_l == "refedit":
            re_w = _RefEditWidget(cval, self._bridge, host_parent)
            re_w.line_edit.textChanged.connect(
                lambda _txt, n=cname: self._on_ui_control_changed(n)
            )
            widget = re_w
        elif kind_l == "commandbutton":
            btn = QPushButton(ccap or cname, host_parent)
            btn.clicked.connect(lambda _c=False, n=cname: self.trigger_control_click(n))
            widget = btn
        elif kind_l == "togglebutton":
            tbtn = QPushButton(ccap or cname, host_parent)
            tbtn.setCheckable(True)
            tbtn.setChecked(_coerce_bool(cval))
            tbtn.toggled.connect(lambda _chk, n=cname: self._on_toggle_or_check(n))
            widget = tbtn
        elif kind_l == "checkbox":
            chk = QCheckBox(ccap or cname, host_parent)
            chk.setChecked(_coerce_bool(cval))
            chk.toggled.connect(lambda _chk, n=cname: self._on_toggle_or_check(n))
            widget = chk
        elif kind_l == "optionbutton":
            rad = QRadioButton(ccap or cname, host_parent)
            rad.setChecked(_coerce_bool(cval))
            rad.toggled.connect(lambda _chk, n=cname: self._on_toggle_or_check(n))
            widget = rad
        elif kind_l == "listbox":
            lw = QListWidget(host_parent)
            for it in items:
                lw.addItem(it)
            if cval:
                for idx in range(lw.count()):
                    if lw.item(idx).text() == cval:
                        lw.setCurrentRow(idx)
                        break
            lw.currentTextChanged.connect(lambda _t, n=cname: self._on_ui_control_changed(n))
            widget = lw
        elif kind_l == "combobox":
            cb = QComboBox(host_parent)
            cb.setEditable(True)
            for it in items:
                cb.addItem(it)
            if cval:
                cb.setCurrentText(cval)
            cb.currentTextChanged.connect(lambda _t, n=cname: self._on_ui_control_changed(n))
            widget = cb
        elif kind_l == "spinbutton":
            spn = QSpinBox(host_parent)
            min_v = int(ctrl["min_val"]) if ctrl.get("min_val") is not None else 0
            max_v = int(ctrl["max_val"]) if ctrl.get("max_val") is not None else 100
            if max_v < min_v:
                max_v = min_v
            step = int(ctrl["small_change"]) if ctrl.get("small_change") else 1
            spn.setRange(min_v, max_v)
            spn.setSingleStep(max(1, step))
            spn.setValue(max(min_v, min(max_v, _coerce_int(cval, min_v))))
            spn.valueChanged.connect(lambda _v, n=cname: self._on_ui_control_changed(n))
            widget = spn
        elif kind_l == "scrollbar":
            orient = Qt.Orientation.Horizontal if w >= h else Qt.Orientation.Vertical
            sb = QScrollBar(orient, host_parent)
            min_v = int(ctrl["min_val"]) if ctrl.get("min_val") is not None else 0
            max_v = int(ctrl["max_val"]) if ctrl.get("max_val") is not None else 100
            if max_v < min_v:
                max_v = min_v
            s_step = int(ctrl["small_change"]) if ctrl.get("small_change") else 1
            l_step = int(ctrl["large_change"]) if ctrl.get("large_change") else 10
            sb.setRange(min_v, max_v)
            sb.setSingleStep(max(1, s_step))
            sb.setPageStep(max(1, l_step))
            sb.setValue(max(min_v, min(max_v, _coerce_int(cval, min_v))))
            sb.valueChanged.connect(lambda _v, n=cname: self._on_ui_control_changed(n))
            widget = sb
        elif kind_l == "image":
            img = QLabel(host_parent)
            size_mode = int(ctrl.get("picture_size_mode") or 0)
            pm = _load_image_pixmap(ctrl)
            if pm is not None:
                if size_mode == 1:
                    img.setScaledContents(True)
                    img.setPixmap(pm)
                elif size_mode == 3:
                    img.setPixmap(
                        pm.scaled(
                            w,
                            h,
                            Qt.AspectRatioMode.KeepAspectRatio,
                            Qt.TransformationMode.SmoothTransformation,
                        )
                    )
                else:
                    img.setPixmap(pm)
            elif ccap:
                img.setText(ccap)
            widget = img
        else:
            lbl = QLabel(ccap or cval or cname, host_parent)
            widget = lbl

        widget.setObjectName(cname)
        widget.setGeometry(x, y, w, h)
        widget.setEnabled(bool(ctrl.get("enabled", True)))
        widget.setVisible(bool(ctrl.get("visible", True)))
        self._controls[ck] = (kind, widget)
        self._control_specs[ck] = dict(ctrl)
        self._last_values[ck] = cval
        self._runtime_meta[ck] = {
            "name": cname,
            "kind": kind,
            "caption": ccap or cname,
            "items": list(items),
            "min_val": ctrl.get("min_val"),
            "max_val": ctrl.get("max_val"),
            "small_change": ctrl.get("small_change"),
            "large_change": ctrl.get("large_change"),
            "enabled": bool(ctrl.get("enabled", True)),
            "visible": bool(ctrl.get("visible", True)),
            "left": x,
            "top": y,
            "width": w,
            "height": h,
            "parent": ctrl.get("parent"),
            "page_index": ctrl.get("page_index"),
            "order": int(ctrl["order"]) if ctrl.get("order") is not None else len(self._runtime_meta),
        }

    def _on_toggle_or_check(self, control_name: str) -> None:
        if self._applying_values:
            return
        self.trigger_control_click(control_name)
        self.trigger_control_change(control_name)

    def _on_ui_control_changed(self, control_name: str) -> None:
        if self._applying_values:
            return
        self.trigger_control_change(control_name)

    def collect_control_values(self) -> dict[str, str]:
        """Read current values of all UserForm controls into a ``{name_lower: value}`` map."""
        out: dict[str, str] = {}
        for ck, (_kind, widget) in self._controls.items():
            if isinstance(widget, _RefEditWidget):
                out[ck] = widget.text()
            elif isinstance(widget, QLineEdit):
                out[ck] = widget.text()
            elif isinstance(widget, (QCheckBox, QRadioButton)):
                out[ck] = "True" if widget.isChecked() else "False"
            elif isinstance(widget, QPushButton):
                if widget.isCheckable():
                    out[ck] = "True" if widget.isChecked() else "False"
                else:
                    out[ck] = widget.text()
            elif isinstance(widget, QSpinBox):
                out[ck] = str(widget.value())
            elif isinstance(widget, QScrollBar):
                out[ck] = str(widget.value())
            elif isinstance(widget, QTabWidget):
                out[ck] = str(max(0, widget.currentIndex()))
            elif isinstance(widget, QTabBar):
                out[ck] = str(max(0, widget.currentIndex()))
            elif isinstance(widget, QListWidget):
                item = widget.currentItem()
                out[ck] = item.text() if item is not None else ""
            elif isinstance(widget, QComboBox):
                out[ck] = widget.currentText()
            elif isinstance(widget, QGroupBox):
                out[ck] = widget.title()
            elif isinstance(widget, QLabel):
                out[ck] = widget.text()
        return out

    def apply_control_values(self, values: dict[str, Any]) -> None:
        """Apply updated VBA control values back onto the Qt widgets."""
        self._applying_values = True
        try:
            for ck, raw_val in values.items():
                entry = self._controls.get(ck.lower())
                if entry is None:
                    continue
                kind, widget = entry
                sval = str(raw_val)
                if isinstance(widget, _RefEditWidget):
                    widget.setText(sval)
                elif isinstance(widget, QLineEdit):
                    widget.setText(sval)
                elif isinstance(widget, (QCheckBox, QRadioButton)):
                    widget.setChecked(_coerce_bool(sval))
                elif isinstance(widget, QPushButton):
                    if widget.isCheckable():
                        widget.setChecked(_coerce_bool(sval))
                    elif sval:
                        widget.setText(sval)
                elif isinstance(widget, QSpinBox):
                    v = _coerce_int(sval, widget.value())
                    widget.setValue(max(widget.minimum(), min(widget.maximum(), v)))
                elif isinstance(widget, QScrollBar):
                    v = _coerce_int(sval, widget.value())
                    widget.setValue(max(widget.minimum(), min(widget.maximum(), v)))
                elif isinstance(widget, (QTabWidget, QTabBar)):
                    idx = _coerce_int(sval, widget.currentIndex())
                    if 0 <= idx < widget.count():
                        widget.setCurrentIndex(idx)
                elif isinstance(widget, QListWidget):
                    for idx in range(widget.count()):
                        if widget.item(idx).text() == sval:
                            widget.setCurrentRow(idx)
                            break
                elif isinstance(widget, QComboBox):
                    widget.setCurrentText(sval)
                elif isinstance(widget, QGroupBox):
                    if sval:
                        widget.setTitle(sval)
                elif isinstance(widget, QLabel):
                    if kind.lower() != "image":
                        key_l = ck.lower()
                        if sval and sval != self._last_values.get(key_l, ""):
                            widget.setText(sval)
                        self._last_values[key_l] = sval
                if not isinstance(widget, QLabel):
                    self._last_values[ck.lower()] = sval
        finally:
            self._applying_values = False

    def _sync_dynamic_controls(self, meta: dict[str, Any]) -> None:
        if not isinstance(meta, dict):
            return
        self._applying_values = True
        try:
            # Remove deleted controls first cleanly and record tombstones
            for ck, m in meta.items():
                if not isinstance(m, dict) or not m.get("removed"):
                    continue
                key_l = str(ck).lower()
                self._removed_controls.add(key_l)
                self._just_built_controls.discard(key_l)
                self._last_values.pop(key_l, None)
                old = self._controls.pop(key_l, None)
                self._runtime_meta.pop(key_l, None)
                self._control_specs.pop(key_l, None)
                if old is not None:
                    _, old_w = old
                    old_w.setParent(None)
                    old_w.deleteLater()

            # Build newly added dynamic controls in deterministic order (containers before children)
            pending = [
                (str(ck).lower(), str(ck), m)
                for ck, m in meta.items()
                if isinstance(m, dict)
                and not m.get("removed")
                and str(ck).lower() not in self._controls
            ]
            pending.sort(key=lambda item: (int(item[2].get("order") or 0), item[0]))
            containers = {"frame", "multipage"}
            ordered = [it for it in pending if str(it[2].get("kind") or "").lower() in containers] + [
                it for it in pending if str(it[2].get("kind") or "").lower() not in containers
            ]
            for key_l, ck_orig, m in ordered:
                self._removed_controls.discard(key_l)
                ctrl_name = str(m.get("name") or ck_orig)
                dyn_spec = {
                    "name": ctrl_name,
                    "kind": str(m.get("kind") or "Label"),
                    "caption": str(m.get("caption") or ctrl_name),
                    "value": "",
                    "left": int(m.get("left") or 12),
                    "top": int(m.get("top") or 12),
                    "width": max(24, int(m.get("width") or 120)),
                    "height": max(18, int(m.get("height") or 24)),
                    "items": list(m.get("items") or []),
                    "parent": m.get("parent"),
                    "page_index": m.get("page_index"),
                    "min_val": m.get("min_val"),
                    "max_val": m.get("max_val"),
                    "small_change": m.get("small_change"),
                    "large_change": m.get("large_change"),
                    "enabled": bool(m.get("enabled", True)),
                    "visible": bool(m.get("visible", True)),
                    "order": int(m.get("order") or len(self._runtime_meta)),
                }
                self._build_control(dyn_spec)
                self._just_built_controls.add(key_l)
        finally:
            self._applying_values = False

    def _apply_control_meta(self, meta: dict[str, Any], *, is_init: bool = False) -> None:
        if not isinstance(meta, dict):
            return
        self._sync_dynamic_controls(meta)
        self._applying_values = True
        try:
            for ck, m in meta.items():
                if not isinstance(m, dict) or m.get("removed"):
                    continue
                key_l = str(ck).lower()
                self._removed_controls.discard(key_l)
                entry = self._controls.get(key_l)
                if entry is None:
                    continue
                kind, widget = entry
                kind_l = kind.lower()
                prev = self._runtime_meta.get(key_l) or {}
                just_built = key_l in self._just_built_controls

                # Update dynamic geometry when VBA changed Left/Top/Width/Height
                new_l = int(m.get("left") or 0)
                new_t = int(m.get("top") or 0)
                new_w = int(m.get("width") or 0)
                new_h = int(m.get("height") or 0)
                if new_w > 0 and new_h > 0:
                    gx = max(4, new_l)
                    gy = max(4, new_t)
                    gw = max(24, new_w)
                    gh = max(18, new_h)
                    if (gx, gy, gw, gh) != (
                        widget.x(),
                        widget.y(),
                        widget.width(),
                        widget.height(),
                    ):
                        widget.setGeometry(gx, gy, gw, gh)

                if "enabled" in m:
                    m_en = bool(m["enabled"])
                    if widget.isEnabled() != m_en:
                        widget.setEnabled(m_en)
                if "visible" in m:
                    m_vis = bool(m["visible"])
                    if is_init or m_vis != bool(prev.get("visible", True)):
                        widget.setVisible(m_vis)

                if "caption" in m and m["caption"] is not None:
                    cap = str(m["caption"])
                    cap_changed = just_built or (cap != prev.get("caption"))
                    if isinstance(widget, QGroupBox) and widget.title() != cap:
                        widget.setTitle(cap)
                    elif isinstance(widget, (QPushButton, QCheckBox, QRadioButton)) and widget.text() != cap:
                        widget.setText(cap)
                    elif isinstance(widget, QLabel) and kind_l != "image":
                        if (cap_changed or (is_init and cap != widget.objectName())) and widget.text() != cap:
                            widget.setText(cap)

                if isinstance(widget, (QSpinBox, QScrollBar)):
                    cur_min, cur_max = widget.minimum(), widget.maximum()
                    raw_min = m.get("min_val")
                    raw_max = m.get("max_val")
                    use_min = int(raw_min) if raw_min is not None else cur_min
                    use_max = int(raw_max) if raw_max is not None else cur_max
                    if use_max < use_min:
                        use_max = use_min
                    if (use_min, use_max) != (cur_min, cur_max):
                        widget.setRange(use_min, use_max)
                    raw_sc = m.get("small_change")
                    if raw_sc is not None:
                        widget.setSingleStep(max(1, int(raw_sc)))
                    raw_lc = m.get("large_change")
                    if isinstance(widget, QScrollBar) and raw_lc is not None:
                        widget.setPageStep(max(1, int(raw_lc)))

                items = m.get("items")
                if isinstance(items, list):
                    str_items = [str(it) for it in items]
                    if isinstance(widget, QListWidget):
                        existing = [widget.item(i).text() for i in range(widget.count())]
                        if existing != str_items:
                            cur = widget.currentItem().text() if widget.currentItem() else ""
                            widget.clear()
                            for it in str_items:
                                widget.addItem(it)
                            if cur in str_items:
                                widget.setCurrentRow(str_items.index(cur))
                    elif isinstance(widget, QComboBox):
                        existing = [widget.itemText(i) for i in range(widget.count())]
                        if existing != str_items:
                            cur = widget.currentText()
                            widget.clear()
                            for it in str_items:
                                widget.addItem(it)
                            if cur:
                                widget.setCurrentText(cur)
                    elif isinstance(widget, QTabWidget):
                        for i, label in enumerate(str_items):
                            if i < widget.count():
                                widget.setTabText(i, label)
                            else:
                                widget.addTab(QWidget(widget), label)
                    elif isinstance(widget, QTabBar):
                        existing = [widget.tabText(i) for i in range(widget.count())]
                        if existing != str_items:
                            cur_idx = widget.currentIndex()
                            while widget.count():
                                widget.removeTab(0)
                            for label in str_items:
                                widget.addTab(label)
                            if 0 <= cur_idx < widget.count():
                                widget.setCurrentIndex(cur_idx)
                self._runtime_meta[key_l] = dict(m)
            self._just_built_controls.clear()
        finally:
            self._applying_values = False

    def control_widget(self, control_name: str) -> QWidget | None:
        entry = self._controls.get(control_name.strip().lower())
        return entry[1] if entry is not None else None

    def _run_lifecycle_proc(self, proc_name: str, args: list[Any] | None = None) -> dict[str, Any] | None:
        if not self._bridge.workbook.has_vba_module_proc(self._form_name, proc_name):
            return None
        snapshot = self.collect_control_values()
        send_meta = {k: dict(v) for k, v in self._runtime_meta.items()}
        for rk in self._removed_controls:
            if rk not in send_meta:
                send_meta[rk] = {"removed": True, "name": rk}
        res = self._bridge.run_vba_macro(
            proc_name,
            args=args,
            module_name=self._form_name,
            form_controls=snapshot,
            form_control_meta=send_meta,
        )
        meta = res.get("form_control_meta")
        if isinstance(meta, dict):
            self._sync_dynamic_controls(meta)
        updated = res.get("form_controls")
        if isinstance(updated, dict):
            self.apply_control_values(updated)
        if isinstance(meta, dict):
            self._apply_control_meta(meta, is_init=(proc_name == "UserForm_Initialize"))
        if res.get("unloaded"):
            self._unloaded_by_code = True
            self.accept()
        return res

    def trigger_control_click(self, control_name: str) -> dict[str, Any] | None:
        """Execute ``<ControlName>_Click`` inside the UserForm module with live widget values."""
        proc_name = f"{control_name}_Click"
        self._last_error = None
        try:
            return self._run_lifecycle_proc(proc_name)
        except VbaSecurityError:
            raise
        except Exception as exc:  # noqa: BLE001
            self._last_error = str(exc)
            self.error_occurred.emit(self._last_error)
            self.setToolTip(f"UserForm error: {self._last_error}")
            return None

    def trigger_control_change(self, control_name: str) -> dict[str, Any] | None:
        """Execute ``<ControlName>_Change`` inside the UserForm module with live widget values."""
        proc_name = f"{control_name}_Change"
        self._last_error = None
        try:
            return self._run_lifecycle_proc(proc_name)
        except VbaSecurityError:
            raise
        except Exception as exc:  # noqa: BLE001
            self._last_error = str(exc)
            self.error_occurred.emit(self._last_error)
            self.setToolTip(f"UserForm error: {self._last_error}")
            return None

    def _allow_query_close(self, close_mode: int = 0) -> bool:
        if self._unloaded_by_code:
            return True
        if not self._bridge.workbook.has_vba_module_proc(
            self._form_name, "UserForm_QueryClose"
        ):
            return True
        self._last_error = None
        try:
            res = self._run_lifecycle_proc("UserForm_QueryClose", args=[0, int(close_mode)])
        except VbaSecurityError:
            raise
        except Exception as exc:  # noqa: BLE001
            self._last_error = str(exc)
            self.error_occurred.emit(self._last_error)
            self.setToolTip(f"UserForm error: {self._last_error}")
            return False
        if not res:
            return True
        out_args = res.get("args") or []
        if len(out_args) >= 1:
            cancelled = bool(out_args[0])
        else:
            cancelled = bool(res.get("cancelled", False))
        return (not cancelled) or bool(res.get("unloaded", False))

    def activate(self) -> dict[str, Any] | None:
        """Fire ``UserForm_Activate`` once per visible session and sync updated controls."""
        if self._activated:
            return None
        self._activated = True
        if not self._bridge.workbook.has_vba_module_proc(
            self._form_name, "UserForm_Activate"
        ):
            return None
        self._last_error = None
        try:
            return self._run_lifecycle_proc("UserForm_Activate")
        except VbaSecurityError:
            raise
        except Exception as exc:  # noqa: BLE001
            self._last_error = str(exc)
            self.error_occurred.emit(self._last_error)
            self.setToolTip(f"UserForm error: {self._last_error}")
            return None

    def showEvent(self, event: Any) -> None:
        super().showEvent(event)
        if not self._activated:
            self.activate()

    def closeEvent(self, event: QCloseEvent) -> None:
        if not self._allow_query_close(0):
            event.ignore()
            return
        super().closeEvent(event)

    def reject(self) -> None:
        if not self._allow_query_close(0):
            return
        super().reject()
