"""COM-style root ``Application`` and ``Window`` automation objects."""

from __future__ import annotations

from pathlib import Path
from typing import TYPE_CHECKING, Any
import weakref

from .enums import XlCalculation, XlReferenceStyle, XlWindowView
from .objects import Names, WorksheetFunction
from .range_obj import Range
from .workbook import Workbook, Workbooks
from .worksheet import Sheets, Worksheet, Worksheets

if TYPE_CHECKING:
    from hms_excel.bridge import WorkbookBridge

_MISSING = object()

_CALC_NAME_TO_CODE: dict[str, int] = {
    "auto": int(XlCalculation.xlCalculationAutomatic),
    "automatic": int(XlCalculation.xlCalculationAutomatic),
    "manual": int(XlCalculation.xlCalculationManual),
    "auto_except_tables": int(XlCalculation.xlCalculationSemiautomatic),
    "semiautomatic": int(XlCalculation.xlCalculationSemiautomatic),
}

_CALC_CODE_TO_STR: dict[int, str] = {
    -4105: "auto",
    -4135: "manual",
    2: "auto_except_tables",
}

_VIEW_NAME_TO_CODE: dict[str, int] = {
    "normal": int(XlWindowView.xlNormalView),
    "page_break_preview": int(XlWindowView.xlPageBreakPreview),
    "page_layout": int(XlWindowView.xlPageLayoutView),
}

_VIEW_CODE_TO_STR: dict[int, str] = {
    1: "normal",
    2: "page_break_preview",
    3: "page_layout",
}

_PANE_ORDER = ("topLeft", "topRight", "bottomLeft", "bottomRight")


class Pane:
    """COM-style ``Window.Panes(i)`` / ``Window.ActivePane`` viewport quadrant."""

    def __init__(self, app: Application, window: Window, index: int) -> None:
        self._app = app
        self._window = window
        self._index = int(index)

    @property
    def Index(self) -> int:
        return self._index

    @property
    def ScrollRow(self) -> int:
        return self._window._get_pane_scroll(self._index)[0]

    @ScrollRow.setter
    def ScrollRow(self, value: int) -> None:
        _r, c = self._window._get_pane_scroll(self._index)
        self._window._set_pane_scroll(self._index, int(value), c)

    @property
    def ScrollColumn(self) -> int:
        return self._window._get_pane_scroll(self._index)[1]

    @ScrollColumn.setter
    def ScrollColumn(self, value: int) -> None:
        r, _c = self._window._get_pane_scroll(self._index)
        self._window._set_pane_scroll(self._index, r, int(value))

    @property
    def VisibleRange(self) -> Range:
        bridge, sheet = self._window._bridge_and_sheet()
        r0, c0 = self._window._get_pane_scroll(self._index)
        return Range(bridge, sheet, max(0, r0 - 1), max(0, c0 - 1), max(0, r0 + 19), max(0, c0 + 9))

    def Activate(self) -> None:
        self._window._set_active_pane_index(self._index)


class Panes:
    """COM-style 1-based collection ``Window.Panes``."""

    def __init__(self, app: Application, window: Window) -> None:
        self._app = app
        self._window = window

    @property
    def Count(self) -> int:
        return self._window._pane_count()

    def Item(self, key: int) -> Pane:
        idx = int(key)
        cnt = self.Count
        if idx < 1 or idx > cnt:
            raise IndexError(f"Pane index out of range (1..{cnt}): {key}")
        return Pane(self._app, self._window, idx)

    def __call__(self, key: int) -> Pane:
        return self.Item(key)

    def __getitem__(self, key: int) -> Pane:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count

    def __iter__(self):
        for i in range(1, self.Count + 1):
            yield Pane(self._app, self._window, i)


class Window:
    """COM-style ``Application.ActiveWindow`` / ``Application.Windows(i)`` object."""

    def __init__(
        self,
        app: Application,
        *,
        workbook: Workbook | None = None,
        caption: str | None = None,
        ui_window: Any = None,
    ) -> None:
        self._app = app
        self._workbook = workbook
        self._caption = caption
        self._ui_window = ui_window
        self._zoom: int = 100
        self._pane_scrolls: dict[int, tuple[int, int]] = {}
        self._active_pane_idx: int = 1

    def _target_workbook(self) -> Workbook:
        if self._workbook is not None:
            return self._workbook
        return self._app.ActiveWorkbook

    def _bridge_and_sheet(self) -> tuple[WorkbookBridge, str]:
        wb = self._target_workbook()
        return wb._bridge, wb._bridge.active_sheet()

    def _pane_count(self) -> int:
        bridge, sheet = self._bridge_and_sheet()
        fr, fc = bridge.get_freeze_panes(sheet)
        sr, sc = bridge.get_split_panes(sheet)
        r = fr if (fr or fc) else sr
        c = fc if (fr or fc) else sc
        return (2 if r > 0 else 1) * (2 if c > 0 else 1)

    def _pane_keys(self) -> tuple[str, ...]:
        bridge, sheet = self._bridge_and_sheet()
        fr, fc = bridge.get_freeze_panes(sheet)
        sr, sc = bridge.get_split_panes(sheet)
        r = fr if (fr or fc) else sr
        c = fc if (fr or fc) else sc
        if r > 0 and c > 0:
            return ("topLeft", "topRight", "bottomLeft", "bottomRight")
        if r > 0:
            return ("topLeft", "bottomLeft")
        if c > 0:
            return ("topLeft", "topRight")
        return ("topLeft",)

    def _set_active_pane_index(self, idx: int) -> None:
        keys = self._pane_keys()
        clamped = max(1, min(len(keys), int(idx)))
        self._active_pane_idx = clamped
        bridge, sheet = self._bridge_and_sheet()
        sr, sc = bridge.get_split_panes(sheet)
        if sr > 0 or sc > 0:
            bridge.set_split_active_pane(keys[clamped - 1], sheet=sheet)
        if self._ui_window is not None and hasattr(self._ui_window, "grid_canvas"):
            gc = self._ui_window.grid_canvas
            if hasattr(gc, "set_active_pane"):
                gc.set_active_pane(keys[clamped - 1])

    def _get_pane_scroll(self, pane_idx: int) -> tuple[int, int]:
        if self._ui_window is not None and hasattr(self._ui_window, "grid_canvas"):
            gc = self._ui_window.grid_canvas
            keys = self._pane_keys()
            pkey = keys[max(0, min(len(keys) - 1, int(pane_idx) - 1))]
            if hasattr(gc, "pane_scroll"):
                r0, c0 = gc.pane_scroll(pkey)
                return max(1, int(r0) + 1), max(1, int(c0) + 1)
            return max(1, int(gc._top_row) + 1), max(1, int(gc._left_col) + 1)
        return self._pane_scrolls.get(int(pane_idx), (1, 1))

    def _set_pane_scroll(self, pane_idx: int, scroll_row_1: int, scroll_col_1: int) -> None:
        r1 = max(1, int(scroll_row_1))
        c1 = max(1, int(scroll_col_1))
        self._pane_scrolls[int(pane_idx)] = (r1, c1)
        if self._ui_window is not None and hasattr(self._ui_window, "grid_canvas"):
            gc = self._ui_window.grid_canvas
            keys = self._pane_keys()
            pkey = keys[max(0, min(len(keys) - 1, int(pane_idx) - 1))]
            if hasattr(gc, "set_pane_scroll"):
                gc.set_pane_scroll(pkey, r1 - 1, c1 - 1)
            else:
                gc.scroll_to(r1 - 1, c1 - 1)

    @property
    def Caption(self) -> str:
        if self._caption:
            return self._caption
        return self._target_workbook().Name

    @Caption.setter
    def Caption(self, value: str) -> None:
        self._caption = str(value)
        if self._ui_window is not None and hasattr(self._ui_window, "setWindowTitle"):
            self._ui_window.setWindowTitle(f"{self._caption} - HMS-ECELL")

    @property
    def Index(self) -> int:
        wins = self._app._windows
        if self in wins:
            return wins.index(self) + 1
        return 1

    @property
    def Parent(self) -> Workbook:
        return self._target_workbook()

    @property
    def ActiveWorkbook(self) -> Workbook:
        return self._target_workbook()

    @property
    def ActiveSheet(self) -> Worksheet:
        return self._target_workbook().ActiveSheet

    @property
    def ActiveCell(self) -> Range:
        bridge, sheet = self._bridge_and_sheet()
        r, c = bridge.active_cell()
        return Range(bridge, sheet, r, c, r, c)

    @property
    def Selection(self) -> Range:
        bridge, sheet = self._bridge_and_sheet()
        r0, c0, r1, c1 = bridge.selection_range()
        return Range(bridge, sheet, r0, c0, r1, c1)

    @property
    def Split(self) -> bool:
        bridge, sheet = self._bridge_and_sheet()
        fr, fc = bridge.get_freeze_panes(sheet)
        sr, sc = bridge.get_split_panes(sheet)
        return (fr > 0 or fc > 0) or (sr > 0 or sc > 0)

    @Split.setter
    def Split(self, value: bool) -> None:
        bridge, sheet = self._bridge_and_sheet()
        if not value:
            fr, fc = bridge.get_freeze_panes(sheet)
            sr, sc = bridge.get_split_panes(sheet)
            if fr or fc:
                bridge.set_freeze_panes(0, 0, sheet=sheet)
            if sr or sc:
                bridge.set_split_panes(0, 0, sheet=sheet)
        elif not self.Split:
            ar, ac = bridge.active_cell()
            sr = ar if ar > 0 else 1
            sc = ac if ac > 0 else 1
            bridge.set_split_panes(sr, sc, sheet=sheet)

    @property
    def SplitRow(self) -> int:
        bridge, sheet = self._bridge_and_sheet()
        fr, fc = bridge.get_freeze_panes(sheet)
        if fr or fc:
            return int(fr)
        return int(bridge.get_split_panes(sheet)[0])

    @SplitRow.setter
    def SplitRow(self, value: int) -> None:
        bridge, sheet = self._bridge_and_sheet()
        fr, fc = bridge.get_freeze_panes(sheet)
        row_val = max(0, int(value))
        if fr or fc:
            bridge.set_freeze_panes(row_val, int(fc), sheet=sheet)
        else:
            _sr, sc = bridge.get_split_panes(sheet)
            bridge.set_split_panes(row_val, int(sc), sheet=sheet)

    @property
    def SplitColumn(self) -> int:
        bridge, sheet = self._bridge_and_sheet()
        fr, fc = bridge.get_freeze_panes(sheet)
        if fr or fc:
            return int(fc)
        return int(bridge.get_split_panes(sheet)[1])

    @SplitColumn.setter
    def SplitColumn(self, value: int) -> None:
        bridge, sheet = self._bridge_and_sheet()
        fr, fc = bridge.get_freeze_panes(sheet)
        col_val = max(0, int(value))
        if fr or fc:
            bridge.set_freeze_panes(int(fr), col_val, sheet=sheet)
        else:
            sr, _sc = bridge.get_split_panes(sheet)
            bridge.set_split_panes(int(sr), col_val, sheet=sheet)

    @property
    def FreezePanes(self) -> bool:
        bridge, sheet = self._bridge_and_sheet()
        rows, cols = bridge.get_freeze_panes(sheet)
        return rows > 0 or cols > 0

    @FreezePanes.setter
    def FreezePanes(self, value: bool) -> None:
        bridge, sheet = self._bridge_and_sheet()
        if value:
            sr, sc = bridge.get_split_panes(sheet)
            if sr > 0 or sc > 0:
                bridge.set_freeze_panes(int(sr), int(sc), sheet=sheet)
            else:
                fr, fc = bridge.get_freeze_panes(sheet)
                if fr == 0 and fc == 0:
                    ar, ac = bridge.active_cell()
                    if ar > 0 or ac > 0:
                        bridge.set_freeze_panes(ar, ac, sheet=sheet)
        else:
            bridge.set_freeze_panes(0, 0, sheet=sheet)

    @property
    def DisplayGridlines(self) -> bool:
        bridge, sheet = self._bridge_and_sheet()
        return bool(bridge.get_show_gridlines(sheet))

    @DisplayGridlines.setter
    def DisplayGridlines(self, value: bool) -> None:
        bridge, sheet = self._bridge_and_sheet()
        bridge.set_show_gridlines(bool(value), sheet=sheet)

    @property
    def DisplayHeadings(self) -> bool:
        bridge, sheet = self._bridge_and_sheet()
        return bool(bridge.get_show_headings(sheet))

    @DisplayHeadings.setter
    def DisplayHeadings(self, value: bool) -> None:
        bridge, sheet = self._bridge_and_sheet()
        bridge.set_show_headings(bool(value), sheet=sheet)

    @property
    def DisplayRightToLeft(self) -> bool:
        bridge, sheet = self._bridge_and_sheet()
        return bool(bridge.get_right_to_left(sheet))

    @DisplayRightToLeft.setter
    def DisplayRightToLeft(self, value: bool) -> None:
        bridge, sheet = self._bridge_and_sheet()
        bridge.set_right_to_left(bool(value), sheet=sheet)

    @property
    def View(self) -> int:
        bridge, sheet = self._bridge_and_sheet()
        raw = str(bridge.get_window_view(sheet).get("view_mode", "normal")).lower()
        code = _VIEW_NAME_TO_CODE.get(raw, int(XlWindowView.xlNormalView))
        return int(XlWindowView(code))

    @View.setter
    def View(self, value: int | str) -> None:
        bridge, sheet = self._bridge_and_sheet()
        if isinstance(value, int) and not isinstance(value, bool):
            code = int(value)
            if code not in _VIEW_CODE_TO_STR:
                raise ValueError(f"Unsupported XlWindowView code: {code}")
            mode = _VIEW_CODE_TO_STR[code]
        else:
            mode = str(value)
        bridge.set_window_view(view_mode=mode, sheet=sheet)

    @property
    def Zoom(self) -> int:
        if self._ui_window is not None and hasattr(self._ui_window, "grid_canvas"):
            gc = self._ui_window.grid_canvas
            if hasattr(gc, "zoom_percent"):
                return int(round(gc.zoom_percent()))
            return int(round(getattr(gc, "_zoom", 1.0) * 100))
        return int(self._zoom)

    @Zoom.setter
    def Zoom(self, value: int | float | bool) -> None:
        if isinstance(value, bool):
            pct = 100
        else:
            pct = max(10, min(400, int(round(float(value)))))
        self._zoom = pct
        if self._ui_window is not None and hasattr(self._ui_window, "grid_canvas"):
            gc = self._ui_window.grid_canvas
            if hasattr(gc, "set_zoom_percent"):
                gc.set_zoom_percent(pct)

    @property
    def ScrollRow(self) -> int:
        return self._get_pane_scroll(self._active_pane_idx)[0]

    @ScrollRow.setter
    def ScrollRow(self, value: int) -> None:
        _, c1 = self._get_pane_scroll(self._active_pane_idx)
        self._set_pane_scroll(self._active_pane_idx, int(value), c1)

    @property
    def ScrollColumn(self) -> int:
        return self._get_pane_scroll(self._active_pane_idx)[1]

    @ScrollColumn.setter
    def ScrollColumn(self, value: int) -> None:
        r1, _ = self._get_pane_scroll(self._active_pane_idx)
        self._set_pane_scroll(self._active_pane_idx, r1, int(value))

    @property
    def ActivePane(self) -> Pane:
        cnt = self._pane_count()
        idx = max(1, min(cnt, self._active_pane_idx))
        return Pane(self._app, self, idx)

    @property
    def Panes(self) -> Panes:
        return Panes(self._app, self)

    @property
    def Visible(self) -> bool:
        if self._ui_window is not None and hasattr(self._ui_window, "isVisible"):
            return bool(self._ui_window.isVisible())
        return self._app.Visible

    @Visible.setter
    def Visible(self, value: bool) -> None:
        flag = bool(value)
        if self._ui_window is not None:
            if flag and hasattr(self._ui_window, "show"):
                self._ui_window.show()
            elif not flag and hasattr(self._ui_window, "hide"):
                self._ui_window.hide()
        else:
            self._app.Visible = flag

    def Activate(self) -> None:
        self._app._set_active_window(self)
        if self._ui_window is not None and hasattr(self._ui_window, "activateWindow"):
            self._ui_window.raise_()
            self._ui_window.activateWindow()

    def NewWindow(self) -> Window:
        return self._target_workbook().NewWindow()

    def Close(self, SaveChanges: bool | None = None) -> None:  # noqa: N803
        wb = self._target_workbook()
        sibs = [w for w in self._app._windows if w._workbook is wb]
        if len(sibs) > 1:
            self._app._remove_window(self)
            if self._ui_window is not None and hasattr(self._ui_window, "close"):
                self._ui_window.close()
        else:
            wb.Close(SaveChanges=SaveChanges)


class Windows:
    """COM-style 1-based and Caption-indexed ``Application.Windows`` / ``Workbook.Windows``."""

    def __init__(self, app: Application, *, workbook: Workbook | None = None) -> None:
        self._app = app
        self._workbook = workbook

    def _items(self) -> list[Window]:
        if self._workbook is None:
            return list(self._app._windows)
        return [w for w in self._app._windows if w._workbook is self._workbook]

    @property
    def Count(self) -> int:
        return len(self._items())

    def Arrange(
        self,
        ArrangeStyle: int = 1,  # noqa: N803
        ActiveWorkbook: bool = False,  # noqa: N803
        SyncHorizontal: bool = False,  # noqa: N803
        SyncVertical: bool = False,  # noqa: N803
    ) -> bool:
        del SyncHorizontal, SyncVertical
        if self._app._arrange_windows_handler is not None:
            self._app._arrange_windows_handler(int(ArrangeStyle), bool(ActiveWorkbook))
        return True

    def Item(self, key: int | str) -> Window:
        wins = self._items()
        if isinstance(key, int):
            if key < 1 or key > len(wins):
                raise IndexError(f"Window index out of range (1-based): {key}")
            return wins[key - 1]
        low = str(key).lower()
        for w in wins:
            if w.Caption.lower() == low:
                return w
        raise KeyError(f"Window not found: {key!r}")

    def __call__(self, key: int | str) -> Window:
        return self.Item(key)

    def __getitem__(self, key: int | str) -> Window:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count

    def __iter__(self):
        return iter(self._items())


class Application:
    """COM-style Excel ``Application`` entrypoint managing open workbooks and dispatch."""

    Version: str = "16.0"
    Name: str = "HMS-ECELL"

    def __init__(
        self,
        bridge: WorkbookBridge | None = None,
        *,
        window: Any = None,
    ) -> None:
        self._window = window
        self._workbooks: list[Workbook] = []
        self._active_workbook: Workbook | None = None
        self._windows: list[Window] = []
        self._active_window: Window | None = None
        self._new_window_handler: Any = None
        self._arrange_windows_handler: Any = None
        self._book_seq = 0
        self._visible = False
        self._display_alerts = True
        self._screen_updating = True
        self._paused_bridges: list[WorkbookBridge] = []
        self._copy_clipboard: dict[str, Any] | None = None
        self._status_bar: str = "FALSE"
        self._worksheet_function = WorksheetFunction(self)

        if bridge is not None:
            wb = Workbook(bridge, application=self, name="Book1")
            self._register_workbook(wb, activate=True)
        elif window is not None and hasattr(window, "bridge"):
            wb = Workbook(window.bridge, application=self, name="Book1")
            self._register_workbook(wb, activate=True)
        else:
            from hms_excel.bridge import WorkbookBridge as _WorkbookBridge

            self._book_seq = 1
            wb = Workbook(_WorkbookBridge(), application=self, name="Book1")
            self._register_workbook(wb, activate=True)

    def _next_book_number(self) -> int:
        self._book_seq += 1
        return self._book_seq

    def _relabel_workbook_windows(self, wb: Workbook) -> None:
        sibs = [w for w in self._windows if w._workbook is wb]
        if len(sibs) == 1:
            sibs[0]._caption = None
        elif len(sibs) > 1:
            for i, w in enumerate(sibs, start=1):
                w._caption = f"{wb.Name}:{i}"

    def _register_workbook(self, wb: Workbook, *, activate: bool = True) -> None:
        wb._application = self
        wb._bridge._com_application = weakref.ref(self)
        if wb not in self._workbooks:
            self._workbooks.append(wb)
        if not any(w._workbook is wb for w in self._windows):
            ui_w = self._window if (len(self._windows) == 0 and self._window is not None) else None
            win = Window(self, workbook=wb, ui_window=ui_w)
            self._windows.append(win)
        else:
            win = next(w for w in self._windows if w._workbook is wb)
        if activate or self._active_workbook is None:
            self._active_workbook = wb
            self._active_window = win
        if not self._screen_updating and wb._bridge not in self._paused_bridges:
            wb._bridge.blockSignals(True)
            self._paused_bridges.append(wb._bridge)

    def _set_active_workbook(self, wb: Workbook) -> None:
        if wb not in self._workbooks:
            self._register_workbook(wb, activate=True)
        self._active_workbook = wb
        if self._active_window is None or self._active_window._workbook is not wb:
            self._active_window = next(
                (w for w in self._windows if w._workbook is wb),
                None,
            )

    def _set_active_window(self, win: Window) -> None:
        if win not in self._windows:
            self._windows.append(win)
        self._active_window = win
        if win._workbook is not None:
            self._active_workbook = win._workbook

    def _add_window_for_workbook(self, wb: Workbook, *, ui_window: Any = None) -> Window:
        if wb not in self._workbooks:
            self._register_workbook(wb, activate=True)
        win = Window(self, workbook=wb, ui_window=ui_window)
        self._windows.append(win)
        self._relabel_workbook_windows(wb)
        self._active_workbook = wb
        self._active_window = win
        if ui_window is None and self._new_window_handler is not None:
            created_ui = self._new_window_handler(wb, win)
            if created_ui is not None:
                win._ui_window = created_ui
        return win

    def _remove_window(self, win: Window) -> None:
        wb = win._workbook
        if win in self._windows:
            self._windows.remove(win)
        if wb is not None:
            self._relabel_workbook_windows(wb)
        if self._active_window is win:
            self._active_window = self._windows[-1] if self._windows else None
            if self._active_window is not None and self._active_window._workbook is not None:
                self._active_workbook = self._active_window._workbook

    def _remove_workbook(self, wb: Workbook) -> None:
        for w in [w for w in self._windows if w._workbook is wb]:
            self._windows.remove(w)
            if self._active_window is w:
                self._active_window = None
        if wb in self._workbooks:
            self._workbooks.remove(wb)
        if wb._bridge in self._paused_bridges:
            wb._bridge.blockSignals(False)
            self._paused_bridges.remove(wb._bridge)
        if self._active_workbook is wb:
            self._active_workbook = self._workbooks[-1] if self._workbooks else None
        if self._active_window is None:
            self._active_window = self._windows[-1] if self._windows else None

    @property
    def Workbooks(self) -> Workbooks:
        return Workbooks(self)

    @property
    def ActiveWorkbook(self) -> Workbook:
        if self._active_workbook is None:
            raise RuntimeError("No active workbook is open")
        return self._active_workbook

    @property
    def ActiveSheet(self) -> Worksheet:
        return self.ActiveWorkbook.ActiveSheet

    @property
    def ActiveWindow(self) -> Window:
        if self._active_window is not None:
            return self._active_window
        return Window(self)

    @property
    def Windows(self) -> Windows:
        return Windows(self)

    @property
    def ActiveCell(self) -> Range:
        bridge = self.ActiveWorkbook._bridge
        r, c = bridge.active_cell()
        return Range(bridge, bridge.active_sheet(), r, c, r, c)

    @property
    def Selection(self) -> Range:
        bridge = self.ActiveWorkbook._bridge
        r0, c0, r1, c1 = bridge.selection_range()
        return Range(bridge, bridge.active_sheet(), r0, c0, r1, c1)

    @property
    def Worksheets(self) -> Worksheets:
        return self.ActiveWorkbook.Worksheets

    @property
    def Sheets(self) -> Sheets:
        return self.ActiveWorkbook.Sheets

    @property
    def Names(self) -> Names:
        return self.ActiveWorkbook.Names

    @property
    def WorksheetFunction(self) -> WorksheetFunction:
        return self._worksheet_function

    def Range(self, cell1: str | Range, cell2: str | Range | None = None) -> Range:
        return self.ActiveSheet.Range(cell1, cell2)

    @property
    def Cells(self) -> Range:
        return self.ActiveSheet.Cells

    @property
    def Rows(self) -> Any:
        return self.ActiveSheet.Rows

    @property
    def Columns(self) -> Any:
        return self.ActiveSheet.Columns

    @property
    def Calculation(self) -> int:
        raw = self.ActiveWorkbook._bridge.get_calc_mode().lower()
        code = _CALC_NAME_TO_CODE.get(raw, int(XlCalculation.xlCalculationAutomatic))
        return int(XlCalculation(code))

    @Calculation.setter
    def Calculation(self, value: int | str) -> None:
        if isinstance(value, int) and not isinstance(value, bool):
            code = int(value)
            if code not in _CALC_CODE_TO_STR:
                raise ValueError(f"Unsupported XlCalculation code: {code}")
            mode = _CALC_CODE_TO_STR[code]
        else:
            raw = str(value).strip()
            low = raw.lower()
            if low in ("xlcalculationautomatic", "automatic", "auto"):
                mode = "automatic"
            elif low in ("xlcalculationmanual", "manual"):
                mode = "manual"
            elif low in ("xlcalculationsemiautomatic", "semiautomatic"):
                mode = "semiautomatic"
            else:
                mode = raw
        self.ActiveWorkbook._bridge.set_calc_mode(mode)

    @property
    def ReferenceStyle(self) -> int:
        return int(
            XlReferenceStyle.xlR1C1
            if self.ActiveWorkbook._bridge.get_r1c1_mode()
            else XlReferenceStyle.xlA1
        )

    @ReferenceStyle.setter
    def ReferenceStyle(self, value: int | str) -> None:
        if isinstance(value, int) and not isinstance(value, bool):
            code = int(value)
            if code == int(XlReferenceStyle.xlR1C1):
                enabled = True
            elif code == int(XlReferenceStyle.xlA1):
                enabled = False
            else:
                raise ValueError(f"Unsupported XlReferenceStyle code: {code}")
        elif isinstance(value, str):
            norm = value.strip().lower()
            if norm in ("r1c1", "xlr1c1"):
                enabled = True
            elif norm in ("a1", "xla1"):
                enabled = False
            else:
                raise ValueError(f"Unsupported ReferenceStyle: {value!r}")
        else:
            raise ValueError(f"Unsupported ReferenceStyle: {value!r}")
        self.ActiveWorkbook._bridge.set_r1c1_mode(enabled)

    @property
    def Iteration(self) -> bool:
        return self.ActiveWorkbook._bridge.get_iterate()

    @Iteration.setter
    def Iteration(self, value: bool) -> None:
        self.ActiveWorkbook._bridge.set_iterate(bool(value))

    @property
    def MaxIterations(self) -> int:
        return self.ActiveWorkbook._bridge.get_iterate_count()

    @MaxIterations.setter
    def MaxIterations(self, value: int) -> None:
        self.ActiveWorkbook._bridge.set_iterate_count(int(value))

    @property
    def MaxChange(self) -> float:
        return self.ActiveWorkbook._bridge.get_iterate_delta()

    @MaxChange.setter
    def MaxChange(self, value: float) -> None:
        self.ActiveWorkbook._bridge.set_iterate_delta(float(value))

    @property
    def Visible(self) -> bool:
        if self._window is not None and hasattr(self._window, "isVisible"):
            return bool(self._window.isVisible())
        return self._visible

    @Visible.setter
    def Visible(self, value: bool) -> None:
        flag = bool(value)
        self._visible = flag
        if self._window is not None:
            if flag and hasattr(self._window, "show"):
                self._window.show()
            elif not flag and hasattr(self._window, "hide"):
                self._window.hide()

    @property
    def DisplayAlerts(self) -> bool:
        return self._display_alerts

    @DisplayAlerts.setter
    def DisplayAlerts(self, value: bool) -> None:
        self._display_alerts = bool(value)

    @property
    def ScreenUpdating(self) -> bool:
        return self._screen_updating

    @ScreenUpdating.setter
    def ScreenUpdating(self, value: bool) -> None:
        flag = bool(value)
        if flag == self._screen_updating:
            return
        self._screen_updating = flag
        if not flag:
            if self._window is not None and hasattr(self._window, "setUpdatesEnabled"):
                self._window.setUpdatesEnabled(False)
            for wb in self._workbooks:
                if wb._bridge not in self._paused_bridges:
                    wb._bridge.blockSignals(True)
                    self._paused_bridges.append(wb._bridge)
        else:
            for br in list(self._paused_bridges):
                br.blockSignals(False)
                active = br.active_sheet()
                br.sheets_modified.emit()
                br.sheet_changed.emit(active)
                br.dimensions_changed.emit(active)
                br.style_changed.emit(active)
                br.cells_changed.emit(active)
                br.freeze_panes_changed.emit(active)
                br.selection_changed.emit()
                br.options_changed.emit()
                br.undo_state_changed.emit(br.can_undo(), br.can_redo())
                br.dirty_changed.emit(br.is_dirty)
            self._paused_bridges.clear()
            if self._window is not None and hasattr(self._window, "setUpdatesEnabled"):
                self._window.setUpdatesEnabled(True)

    @property
    def CutCopyMode(self) -> int:
        if self._copy_clipboard is None:
            return 0
        is_cut = (
            bool(self._copy_clipboard.get("cut", False))
            or str(self._copy_clipboard.get("mode", "")).lower() == "cut"
        )
        return 2 if is_cut else 1

    @CutCopyMode.setter
    def CutCopyMode(self, value: bool | int | None) -> None:
        if value is False or value is None or int(value) == 0:
            self._copy_clipboard = None
            for wb in self._workbooks:
                wb._bridge._com_copy_snapshot = None
        elif self._copy_clipboard is not None:
            code = int(value) if not isinstance(value, bool) else 1
            self._copy_clipboard["cut"] = code == 2
            self._copy_clipboard["mode"] = "cut" if code == 2 else "copy"

    @property
    def StatusBar(self) -> str:
        return self._status_bar

    @StatusBar.setter
    def StatusBar(self, value: str | bool | None) -> None:
        if value is False or value is None:
            self._status_bar = "FALSE"
            if self._window is not None and hasattr(self._window, "statusBar"):
                sb = self._window.statusBar()
                if sb is not None and hasattr(sb, "clearMessage"):
                    sb.clearMessage()
        elif value is True:
            self._status_bar = "TRUE"
        else:
            self._status_bar = str(value)
            if self._window is not None and hasattr(self._window, "statusBar"):
                sb = self._window.statusBar()
                if sb is not None and hasattr(sb, "showMessage"):
                    sb.showMessage(self._status_bar)

    def Calculate(self) -> None:
        self.ActiveWorkbook._bridge.recalculate()

    def CalculateFull(self) -> None:
        self.ActiveWorkbook._bridge.recalculate()

    def Evaluate(self, expr: str) -> Any:
        bridge = self.ActiveWorkbook._bridge
        res = bridge.evaluate_expression(str(expr), sheet=bridge.active_sheet())
        if isinstance(res, list):
            return tuple(
                tuple(cell for cell in row) if isinstance(row, list) else row for row in res
            )
        return res

    @staticmethod
    def _coerce_run_return(val: Any) -> Any:
        if isinstance(val, list):
            return tuple(
                tuple(Application._coerce_run_return(cell) for cell in row)
                if isinstance(row, list)
                else Application._coerce_run_return(row)
                for row in val
            )
        return val

    def _resolve_macro_target(self, macro: str) -> tuple[Workbook, str | None, str]:
        raw = str(macro or "").strip()
        if not raw:
            raise ValueError("Macro name cannot be empty")
        target_wb = self.ActiveWorkbook
        fallback_module: str | None = None
        if "!" in raw:
            book_part, proc_part = raw.split("!", 1)
            bname = book_part.strip()
            if bname.startswith("'") and bname.endswith("'") and len(bname) >= 2:
                bname = bname[1:-1].replace("''", "'")
            if bname:
                low_b = bname.lower()
                matched = next(
                    (
                        wb
                        for wb in self._workbooks
                        if wb.Name.lower() == low_b
                        or wb.FullName.lower() == low_b
                        or Path(wb.Name).stem.lower() == low_b
                    ),
                    None,
                )
                if matched is not None:
                    target_wb = matched
                else:
                    sh_names = {s.lower() for s in target_wb._bridge.sheet_names()}
                    mod_names = {
                        str(m.get("name", "")).lower()
                        for m in target_wb._bridge.list_vba_modules()
                    }
                    if low_b in sh_names or low_b in mod_names:
                        fallback_module = bname
                    else:
                        raise KeyError(f"Workbook not found for Application.Run: {bname!r}")
        else:
            proc_part = raw
        proc_part = proc_part.strip()
        module_name: str | None = fallback_module
        if "." in proc_part:
            mod, pname = proc_part.rsplit(".", 1)
            module_name = mod.strip() or fallback_module
            proc_name = pname.strip()
        else:
            proc_name = proc_part
        if not proc_name:
            raise ValueError(f"Invalid macro procedure reference: {macro!r}")
        return target_wb, module_name, proc_name

    def Run(
        self,
        Macro: str | None = None,  # noqa: N803
        Arg1: Any = _MISSING,  # noqa: N803
        Arg2: Any = _MISSING,  # noqa: N803
        Arg3: Any = _MISSING,  # noqa: N803
        Arg4: Any = _MISSING,  # noqa: N803
        Arg5: Any = _MISSING,  # noqa: N803
        Arg6: Any = _MISSING,  # noqa: N803
        Arg7: Any = _MISSING,  # noqa: N803
        Arg8: Any = _MISSING,  # noqa: N803
        Arg9: Any = _MISSING,  # noqa: N803
        Arg10: Any = _MISSING,  # noqa: N803
        Arg11: Any = _MISSING,  # noqa: N803
        Arg12: Any = _MISSING,  # noqa: N803
        Arg13: Any = _MISSING,  # noqa: N803
        Arg14: Any = _MISSING,  # noqa: N803
        Arg15: Any = _MISSING,  # noqa: N803
        Arg16: Any = _MISSING,  # noqa: N803
        Arg17: Any = _MISSING,  # noqa: N803
        Arg18: Any = _MISSING,  # noqa: N803
        Arg19: Any = _MISSING,  # noqa: N803
        Arg20: Any = _MISSING,  # noqa: N803
        Arg21: Any = _MISSING,  # noqa: N803
        Arg22: Any = _MISSING,  # noqa: N803
        Arg23: Any = _MISSING,  # noqa: N803
        Arg24: Any = _MISSING,  # noqa: N803
        Arg25: Any = _MISSING,  # noqa: N803
        Arg26: Any = _MISSING,  # noqa: N803
        Arg27: Any = _MISSING,  # noqa: N803
        Arg28: Any = _MISSING,  # noqa: N803
        Arg29: Any = _MISSING,  # noqa: N803
        Arg30: Any = _MISSING,  # noqa: N803
    ) -> Any:
        """Execute a VBA Sub or Function in the active or named workbook matching ``Application.Run``."""
        if not Macro:
            raise ValueError("Macro name is required for Application.Run")
        target_wb, module_name, proc_name = self._resolve_macro_target(Macro)
        raw_args = [
            Arg1, Arg2, Arg3, Arg4, Arg5, Arg6, Arg7, Arg8, Arg9, Arg10,
            Arg11, Arg12, Arg13, Arg14, Arg15, Arg16, Arg17, Arg18, Arg19, Arg20,
            Arg21, Arg22, Arg23, Arg24, Arg25, Arg26, Arg27, Arg28, Arg29, Arg30,
        ]
        while raw_args and raw_args[-1] is _MISSING:
            raw_args.pop()
        call_args: list[Any] = []
        for item in raw_args:
            if item is _MISSING:
                call_args.append(None)
            elif hasattr(item, "_as_wf_ref") and hasattr(item, "Value"):
                call_args.append(item.Value)
            else:
                call_args.append(item)
        res = target_wb._bridge.run_vba_macro(
            proc_name,
            args=call_args,
            sheet=target_wb._bridge.active_sheet(),
            module_name=module_name,
        )
        if res.get("error"):
            raise RuntimeError(str(res["error"]))
        return self._coerce_run_return(res.get("value"))

    def RunMacroScript(
        self, code: str, extra_globals: dict[str, Any] | None = None
    ) -> dict[str, Any]:
        """Execute a recorded or user-authored automation script against this Application."""
        from .runner import run_automation_script

        return run_automation_script(self, code, extra_globals)

    @staticmethod
    def InchesToPoints(inches: float) -> float:
        return float(inches) * 72.0

    @staticmethod
    def CentimetersToPoints(cm: float) -> float:
        return (float(cm) / 2.54) * 72.0

    def Quit(self) -> None:
        if not self._screen_updating:
            self.ScreenUpdating = True
        for wb in list(self._workbooks):
            wb.Close(SaveChanges=False)
        if self._window is not None and hasattr(self._window, "close"):
            self._window.close()
