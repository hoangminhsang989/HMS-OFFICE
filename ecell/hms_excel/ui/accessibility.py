"""Windows UIA / Qt Accessibility (QAccessibleInterface) support for GridCanvas."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import QPoint, QRect
from PySide6.QtGui import (
    QAccessible,
    QAccessibleEvent,
    QAccessibleInterface,
    QAccessibleValueChangeEvent,
)
from PySide6.QtWidgets import QAccessibleWidget
import shiboken6

from hms_excel.bridge import coord_to_a1

_FACTORY_INSTALLED: bool = False


def _widget_valid(obj: Any) -> bool:
    return obj is not None and shiboken6.isValid(obj)


def _cell_screen_rect(grid: Any, row: int, col: int) -> QRect:
    try:
        rect = grid._cell_rect(row, col)
    except Exception:
        rect = None
    if rect is not None and not rect.isEmpty():
        tl = grid.mapToGlobal(QPoint(int(rect.left()), int(rect.top())))
        return QRect(tl.x(), tl.y(), max(1, int(rect.width())), max(1, int(rect.height())))
    tl = grid.mapToGlobal(QPoint(0, 0))
    return QRect(tl.x(), tl.y(), 64, 20)


class GridCellAccessible(QAccessibleInterface):
    """Accessible child interface exposing one spreadsheet cell via Windows UIA."""

    def __init__(self, grid: Any, row: int, col: int) -> None:
        super().__init__()
        self._grid = grid
        self._row = int(row)
        self._col = int(col)

    def isValid(self) -> bool:
        return _widget_valid(self._grid)

    def object(self) -> Any:
        return self._grid if _widget_valid(self._grid) else None

    def window(self) -> Any:
        if not _widget_valid(self._grid):
            return None
        top = self._grid.window()
        return top.windowHandle() if _widget_valid(top) else None

    def parent(self) -> QAccessibleInterface | None:
        return QAccessible.queryAccessibleInterface(self._grid) if _widget_valid(self._grid) else None

    def childCount(self) -> int:
        return 0

    def child(self, _index: int) -> QAccessibleInterface | None:
        return None

    def indexOfChild(self, _child: QAccessibleInterface) -> int:
        return -1

    def childAt(self, _x: int, _y: int) -> QAccessibleInterface | None:
        return None

    def role(self) -> QAccessible.Role:
        return QAccessible.Role.Cell

    def state(self) -> QAccessible.State:
        st = QAccessible.State()
        st.selectable = True
        st.focusable = True
        if _widget_valid(self._grid):
            ar, ac = self._grid.active_cell()
            if ar == self._row and ac == self._col:
                st.selected = True
                st.focused = bool(self._grid.hasFocus())
            else:
                r0, c0, r1, c1 = self._grid.selection_range()
                if r0 <= self._row <= r1 and c0 <= self._col <= c1:
                    st.selected = True
        return st

    def rect(self) -> QRect:
        if not _widget_valid(self._grid):
            return QRect()
        return _cell_screen_rect(self._grid, self._row, self._col)

    def text(self, t: QAccessible.Text) -> str:
        if not _widget_valid(self._grid):
            return ""
        bridge = self._grid._bridge
        sheet = bridge.active_sheet()
        a1 = coord_to_a1(self._row, self._col)
        if t == QAccessible.Text.Name:
            return f"{sheet}!{a1}"
        if t == QAccessible.Text.Value:
            return str(bridge.get_cell_display(self._row, self._col, sheet=sheet))
        if t == QAccessible.Text.Description:
            raw = bridge.get_cell_raw_input(self._row, self._col, sheet=sheet)
            if raw and raw.startswith("="):
                return f"Formula {raw}"
            return ""
        return ""

    def setText(self, t: QAccessible.Text, text: str) -> None:
        if t == QAccessible.Text.Value and _widget_valid(self._grid):
            try:
                self._grid._bridge.enter_user_texts([(self._row, self._col, text)])
            except (ValueError, RuntimeError):
                pass

    def interface_cast(self, _itype: QAccessible.InterfaceType) -> Any:
        return None


class GridCanvasAccessible(QAccessibleWidget):
    """Virtualized QAccessibleWidget wrapper exposing active and populated grid cells."""

    def __init__(self, grid: Any) -> None:
        super().__init__(grid, QAccessible.Role.Table, "Spreadsheet Grid")
        self._grid = grid
        self._cell_cache: dict[tuple[int, int], GridCellAccessible] = {}
        self._cached_coords_key: tuple[str, int, int, int] | None = None
        self._cached_coords: list[tuple[int, int]] = []

    def _exposed_coords(self) -> list[tuple[int, int]]:
        if not _widget_valid(self._grid):
            return []
        bridge = self._grid._bridge
        sheet = bridge.active_sheet()
        ar, ac = self._grid.active_cell()
        rev = int(getattr(bridge, "_mutation_seq", 0))
        key = (sheet, ar, ac, rev)
        if self._cached_coords_key == key:
            return self._cached_coords
        coords: list[tuple[int, int]] = [(ar, ac)]
        seen = {(ar, ac)}
        bounds = bridge.used_range(sheet)
        if bounds is not None:
            (r0, c0), (r1, c1) = bounds
            for r, c, _disp, _num in bridge.iter_non_empty_cells(r0, c0, r1, c1, sheet=sheet):
                coord = (int(r), int(c))
                if coord not in seen:
                    seen.add(coord)
                    coords.append(coord)
                    if len(coords) >= 128:
                        break
        self._cached_coords_key = key
        self._cached_coords = coords
        return coords

    def _get_cell_iface(self, row: int, col: int) -> GridCellAccessible:
        key = (int(row), int(col))
        iface = self._cell_cache.get(key)
        if iface is None:
            # Never clear or drop strong references while GridCanvas is alive so UIA pointers cannot dangle.
            iface = GridCellAccessible(self._grid, row, col)
            self._cell_cache[key] = iface
        return iface

    def role(self) -> QAccessible.Role:
        return QAccessible.Role.Table

    def state(self) -> QAccessible.State:
        st = super().state()
        st.focusable = True
        st.selectable = True
        st.multiSelectable = True
        st.focused = bool(_widget_valid(self._grid) and self._grid.hasFocus())
        return st

    def childCount(self) -> int:
        return len(self._exposed_coords())

    def child(self, index: int) -> QAccessibleInterface | None:
        coords = self._exposed_coords()
        if 0 <= index < len(coords):
            r, c = coords[index]
            return self._get_cell_iface(r, c)
        return None

    def indexOfChild(self, child: QAccessibleInterface) -> int:
        if isinstance(child, GridCellAccessible):
            coords = self._exposed_coords()
            try:
                return coords.index((child._row, child._col))
            except ValueError:
                return -1
        return -1

    def childAt(self, x: int, y: int) -> QAccessibleInterface | None:
        if not _widget_valid(self._grid):
            return None
        local = self._grid.mapFromGlobal(QPoint(int(x), int(y)))
        if not self._grid.rect().contains(local):
            return None
        try:
            kind, r, c = self._grid._hit_test(local.toPointF())
        except Exception:
            return None
        if kind == "cell":
            return self._get_cell_iface(r, c)
        return None

    def text(self, t: QAccessible.Text) -> str:
        if not _widget_valid(self._grid):
            return ""
        bridge = self._grid._bridge
        sheet = bridge.active_sheet()
        ar, ac = self._grid.active_cell()
        a1 = coord_to_a1(ar, ac)
        disp = bridge.get_cell_display(ar, ac, sheet=sheet)
        if t == QAccessible.Text.Name:
            return f"Spreadsheet Grid ({sheet})"
        if t == QAccessible.Text.Value:
            return f"{sheet}!{a1}: {disp}" if disp else f"{sheet}!{a1}: (empty)"
        if t == QAccessible.Text.Description:
            raw = bridge.get_cell_raw_input(ar, ac, sheet=sheet)
            parts = [f"Active cell {a1}"]
            if raw and raw.startswith("="):
                parts.append(f"formula {raw}")
            prot = bridge.get_protection_status(sheet)
            if prot.get("sheet_protected"):
                parts.append("protected sheet")
            return ", ".join(parts)
        return super().text(t)


class FormulaBarAccessible(QAccessibleWidget):
    """Accessible wrapper exposing Name Box and Formula Input state via Windows UIA."""

    def __init__(self, bar: Any) -> None:
        super().__init__(bar, QAccessible.Role.Grouping, "Formula Bar")
        self._bar = bar

    def _children(self) -> list[Any]:
        if not _widget_valid(self._bar):
            return []
        return [
            w
            for w in (
                getattr(self._bar, "name_box", None),
                getattr(self._bar, "fx_input", None),
            )
            if _widget_valid(w)
        ]

    def childCount(self) -> int:
        return len(self._children())

    def child(self, index: int) -> QAccessibleInterface | None:
        kids = self._children()
        if 0 <= index < len(kids):
            return QAccessible.queryAccessibleInterface(kids[index])
        return None

    def indexOfChild(self, child: QAccessibleInterface) -> int:
        target = child.object() if child is not None else None
        for idx, widget in enumerate(self._children()):
            if widget is target:
                return idx
        return -1

    def childAt(self, x: int, y: int) -> QAccessibleInterface | None:
        if not _widget_valid(self._bar):
            return None
        local = self._bar.mapFromGlobal(QPoint(x, y))
        for widget in self._children():
            if widget.geometry().contains(local):
                return QAccessible.queryAccessibleInterface(widget)
        return None

    def text(self, t: QAccessible.Text) -> str:
        if not _widget_valid(self._bar):
            return ""
        if t == QAccessible.Text.Name:
            return "Formula Bar"
        if t == QAccessible.Text.Value:
            return self._bar.fx_input.toPlainText()
        if t == QAccessible.Text.Description:
            ref = self._bar.name_box.text().strip() or "A1"
            return f"Reference {ref}"
        return super().text(t)


class SheetTabBarAccessible(QAccessibleWidget):
    """Accessible wrapper exposing worksheet tabs and active sheet via Windows UIA."""

    def __init__(self, tab_bar: Any) -> None:
        super().__init__(tab_bar, QAccessible.Role.PageTabList, "Worksheet Tabs")
        self._tab_bar = tab_bar

    def _tab_widgets(self) -> list[Any]:
        if not _widget_valid(self._tab_bar):
            return []
        buttons = getattr(self._tab_bar, "_tab_buttons", {})
        return [btn for btn in buttons.values() if _widget_valid(btn)]

    def childCount(self) -> int:
        return len(self._tab_widgets())

    def child(self, index: int) -> QAccessibleInterface | None:
        tabs = self._tab_widgets()
        if 0 <= index < len(tabs):
            return QAccessible.queryAccessibleInterface(tabs[index])
        return None

    def indexOfChild(self, child: QAccessibleInterface) -> int:
        target = child.object() if child is not None else None
        for idx, btn in enumerate(self._tab_widgets()):
            if btn is target:
                return idx
        return -1

    def childAt(self, x: int, y: int) -> QAccessibleInterface | None:
        if not _widget_valid(self._tab_bar):
            return None
        local = self._tab_bar.mapFromGlobal(QPoint(x, y))
        for btn in self._tab_widgets():
            mapped = btn.mapTo(self._tab_bar, QPoint(0, 0))
            if QRect(mapped, btn.size()).contains(local):
                return QAccessible.queryAccessibleInterface(btn)
        return None

    def text(self, t: QAccessible.Text) -> str:
        if not _widget_valid(self._tab_bar):
            return ""
        if t == QAccessible.Text.Name:
            return "Worksheet Tabs"
        if t == QAccessible.Text.Value:
            bridge = getattr(self._tab_bar, "_bridge", None)
            return bridge.active_sheet() if bridge is not None else ""
        if t == QAccessible.Text.Description:
            return f"{len(self._tab_widgets())} visible worksheets"
        return super().text(t)


class ExcelRibbonAccessible(QAccessibleWidget):
    """Accessible wrapper exposing Ribbon tabs and collapse state via Windows UIA."""

    def __init__(self, ribbon: Any) -> None:
        super().__init__(ribbon, QAccessible.Role.ToolBar, "Ribbon")
        self._ribbon = ribbon

    def _tab_widgets(self) -> list[Any]:
        if not _widget_valid(self._ribbon):
            return []
        widgets: list[Any] = []
        file_btn = getattr(self._ribbon, "file_button", None)
        if _widget_valid(file_btn) and not file_btn.isHidden():
            widgets.append(file_btn)
        tab_buttons = getattr(self._ribbon, "_tab_buttons", [])
        it = tab_buttons.values() if isinstance(tab_buttons, dict) else tab_buttons
        for btn in it:
            if _widget_valid(btn) and not btn.isHidden():
                widgets.append(btn)
        return widgets

    def childCount(self) -> int:
        return len(self._tab_widgets())

    def child(self, index: int) -> QAccessibleInterface | None:
        tabs = self._tab_widgets()
        if 0 <= index < len(tabs):
            return QAccessible.queryAccessibleInterface(tabs[index])
        return None

    def indexOfChild(self, child: QAccessibleInterface) -> int:
        target = child.object() if child is not None else None
        for idx, btn in enumerate(self._tab_widgets()):
            if btn is target:
                return idx
        return -1

    def childAt(self, x: int, y: int) -> QAccessibleInterface | None:
        if not _widget_valid(self._ribbon):
            return None
        local = self._ribbon.mapFromGlobal(QPoint(x, y))
        for btn in self._tab_widgets():
            mapped = btn.mapTo(self._ribbon, QPoint(0, 0))
            if QRect(mapped, btn.size()).contains(local):
                return QAccessible.queryAccessibleInterface(btn)
        return None

    def text(self, t: QAccessible.Text) -> str:
        if not _widget_valid(self._ribbon):
            return ""
        if t == QAccessible.Text.Name:
            return "Ribbon"
        if t == QAccessible.Text.Value:
            return str(self._ribbon.active_tab())
        if t == QAccessible.Text.Description:
            state = "Collapsed" if self._ribbon.is_collapsed() else "Expanded"
            return f"{state} HMS-ECELL Ribbon ({self.childCount()} tabs)"
        return super().text(t)


def _grid_accessible_factory(_classname: str, obj: Any) -> QAccessibleInterface | None:
    if obj is None:
        return None
    cls_name = type(obj).__name__
    if cls_name == "GridCanvas" and hasattr(obj, "_bridge"):
        return GridCanvasAccessible(obj)
    if cls_name == "FormulaBar" and hasattr(obj, "fx_input") and hasattr(obj, "name_box"):
        return FormulaBarAccessible(obj)
    if cls_name == "SheetTabBar" and hasattr(obj, "_tab_buttons"):
        return SheetTabBarAccessible(obj)
    if cls_name == "ExcelRibbon" and hasattr(obj, "_tab_buttons"):
        return ExcelRibbonAccessible(obj)
    return None


def install_grid_accessibility() -> None:
    """Idempotently register the Windows UIA accessibility factories."""
    global _FACTORY_INSTALLED
    if not _FACTORY_INSTALLED:
        QAccessible.installFactory(_grid_accessible_factory)
        _FACTORY_INSTALLED = True


install_ui_accessibility = install_grid_accessibility


def notify_ui_accessibility(
    widget: Any,
    *,
    value: str | None = None,
    selection: bool = False,
) -> None:
    """Emit accessible value/selection updates cleanly for custom widgets."""
    if not _widget_valid(widget):
        return
    if value is not None:
        QAccessible.updateAccessibility(QAccessibleValueChangeEvent(widget, str(value)))
    if selection:
        QAccessible.updateAccessibility(QAccessibleEvent(widget, QAccessible.Event.Selection))


def notify_grid_accessibility(grid: Any, *, value_changed: bool = False) -> None:
    """Emit accessible focus/selection or value notifications cleanly."""
    if not _widget_valid(grid):
        return
    bridge = getattr(grid, "_bridge", None)
    if bridge is None:
        return
    bridge._mutation_seq = int(getattr(bridge, "_mutation_seq", 0)) + 1
    ar, ac = grid.active_cell()
    disp = str(bridge.get_cell_display(ar, ac))
    if value_changed:
        QAccessible.updateAccessibility(QAccessibleValueChangeEvent(grid, disp))
    QAccessible.updateAccessibility(QAccessibleEvent(grid, QAccessible.Event.Selection))
