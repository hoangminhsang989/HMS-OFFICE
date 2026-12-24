"""COM-style ``Worksheet``, ``Worksheets``, and ``Sheets`` for HMS-ECELL automation."""

from __future__ import annotations

from pathlib import Path
from typing import TYPE_CHECKING, Any

from ._helpers import MAX_COLS, MAX_ROWS, parse_a1_areas, parse_a1_ref
from ._print_helpers import (
    com_export_as_fixed_format,
    com_print_out,
    com_print_preview,
)
from .enums import XlSheetVisibility
from .objects import (
    AutoFilterObj,
    ChartObjects,
    ListObjects,
    Names,
    PageSetup,
    PivotTables,
    Shapes,
    SparklineGroups,
    Tab,
)
from .range_obj import Range

if TYPE_CHECKING:
    from hms_excel.bridge import WorkbookBridge

_VISIBILITY_STR_TO_CODE: dict[str, int] = {
    "visible": int(XlSheetVisibility.xlSheetVisible),
    "hidden": int(XlSheetVisibility.xlSheetHidden),
    "veryhidden": int(XlSheetVisibility.xlSheetVeryHidden),
    "very_hidden": int(XlSheetVisibility.xlSheetVeryHidden),
}

_VISIBILITY_CODE_TO_STR: dict[int, str] = {
    -1: "visible",
    0: "hidden",
    2: "veryHidden",
}


class Worksheet:
    """COM-style ``Worksheet`` wrapper around one sheet on ``WorkbookBridge``."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        name: str,
        *,
        workbook: Any = None,
    ) -> None:
        self._bridge = bridge
        self._name = self._resolve_canonical(name)
        self._workbook = workbook

    def _resolve_canonical(self, candidate: str) -> str:
        low = candidate.lower()
        for nm in self._bridge.sheet_names():
            if nm.lower() == low:
                return nm
        return candidate

    @property
    def Name(self) -> str:
        self._name = self._resolve_canonical(self._name)
        return self._name

    @Name.setter
    def Name(self, value: str) -> None:
        old = self.Name
        new_name = str(value)
        if old == new_name:
            return
        self._bridge.rename_sheet(old, new_name)
        self._name = new_name

    @property
    def Index(self) -> int:
        low = self.Name.lower()
        for i, nm in enumerate(self._bridge.sheet_names(), start=1):
            if nm.lower() == low:
                return i
        raise KeyError(f"Worksheet no longer exists: {self._name!r}")

    @property
    def Visible(self) -> int:
        raw = self._bridge.get_sheet_visibility(self.Name).lower()
        code = _VISIBILITY_STR_TO_CODE.get(raw, -1)
        return int(XlSheetVisibility(code))

    @Visible.setter
    def Visible(self, value: int | bool | str) -> None:
        if isinstance(value, bool):
            vis_str = "visible" if value else "hidden"
        elif isinstance(value, int):
            code = int(value)
            if code not in _VISIBILITY_CODE_TO_STR:
                raise ValueError(f"Unsupported XlSheetVisibility code: {code}")
            vis_str = _VISIBILITY_CODE_TO_STR[code]
        else:
            vis_str = str(value)
        self._bridge.set_sheet_visibility(vis_str, sheet=self.Name)

    @property
    def DisplayRightToLeft(self) -> bool:
        return bool(self._bridge.get_right_to_left(self.Name))

    @DisplayRightToLeft.setter
    def DisplayRightToLeft(self, value: bool) -> None:
        self._bridge.set_right_to_left(bool(value), sheet=self.Name)

    @property
    def Tab(self) -> Tab:
        return Tab(self._bridge, self.Name)

    def Range(self, cell1: str | Range, cell2: str | Range | None = None) -> Range:
        sheet = self.Name
        if isinstance(cell1, Range):
            if cell2 is None:
                return Range(
                    self._bridge,
                    cell1._sheet,
                    cell1._r0,
                    cell1._c0,
                    cell1._r1,
                    cell1._c1,
                    areas=cell1._areas,
                )
            r0, c0, r1, c1 = cell1._r0, cell1._c0, cell1._r1, cell1._c1
            target_sheet = cell1._sheet
        else:
            if cell2 is None:
                parsed_areas = parse_a1_areas(sheet, str(cell1))
                target_sheet = parsed_areas[0][0]
                rects = [(r0, c0, r1, c1) for _, r0, c0, r1, c1 in parsed_areas]
                axis_hint = None
                if len(rects) == 1:
                    _, body = (str(cell1).rsplit("!", 1) + [""])[:2] if "!" in str(cell1) else ("", str(cell1))
                    b = body.strip()
                    if ":" in b and all(ch.isalpha() or ch in ("$", ":") for ch in b):
                        axis_hint = "cols"
                    elif ":" in b and all(ch.isdigit() or ch in ("$", ":") for ch in b):
                        axis_hint = "rows"
                return Range(
                    self._bridge, target_sheet, *rects[0], areas=rects, axis_hint=axis_hint
                )
            target_sheet, r0, c0, r1, c1 = parse_a1_ref(sheet, str(cell1))
        if isinstance(cell2, Range):
            rr0, cc0, rr1, cc1 = cell2._r0, cell2._c0, cell2._r1, cell2._c1
        else:
            _, rr0, cc0, rr1, cc1 = parse_a1_ref(target_sheet, str(cell2))
        r0, r1 = min(r0, rr0), max(r1, rr1)
        c0, c1 = min(c0, cc0), max(c1, cc1)
        return Range(self._bridge, target_sheet, r0, c0, r1, c1)

    @property
    def Cells(self) -> Range:
        return Range(self._bridge, self.Name, 0, 0, MAX_ROWS - 1, MAX_COLS - 1)

    @property
    def Rows(self) -> Any:
        return Range(self._bridge, self.Name, 0, 0, MAX_ROWS - 1, MAX_COLS - 1).Rows

    @property
    def Columns(self) -> Any:
        return Range(self._bridge, self.Name, 0, 0, MAX_ROWS - 1, MAX_COLS - 1).Columns

    @property
    def UsedRange(self) -> Range:
        used = self._bridge.used_range(self.Name)
        if used is None:
            return Range(self._bridge, self.Name, 0, 0, 0, 0)
        (r0, c0), (r1, c1) = used
        return Range(self._bridge, self.Name, r0, c0, r1, c1)

    @property
    def Names(self) -> Names:
        return Names(self._bridge, scope=self.Name)

    @property
    def ListObjects(self) -> ListObjects:
        return ListObjects(self._bridge, self.Name)

    @property
    def ChartObjects(self) -> ChartObjects:
        return ChartObjects(self._bridge, self.Name)

    @property
    def PivotTables(self) -> PivotTables:
        return PivotTables(self._bridge, self.Name)

    @property
    def Shapes(self) -> Shapes:
        return Shapes(self._bridge, self.Name)

    @property
    def PageSetup(self) -> PageSetup:
        return PageSetup(self._bridge, self.Name)

    @property
    def AutoFilter(self) -> AutoFilterObj:
        return AutoFilterObj(self._bridge, self.Name)

    @property
    def SparklineGroups(self) -> SparklineGroups:
        return SparklineGroups(self._bridge, self.Name)

    @property
    def AutoFilterMode(self) -> bool:
        return self._bridge.get_auto_filter_info(sheet=self.Name) is not None

    @AutoFilterMode.setter
    def AutoFilterMode(self, value: bool) -> None:
        if not value and self.AutoFilterMode:
            info = self._bridge.get_auto_filter_info(sheet=self.Name)
            if info and "range" in info:
                r0, c0, r1, c1 = info["range"]
                self._bridge.toggle_auto_filter(r0, c0, r1, c1, enable=False, sheet=self.Name)

    @property
    def FilterMode(self) -> bool:
        info = self._bridge.get_auto_filter_info(sheet=self.Name)
        return bool(info and info.get("columns"))

    def ShowAllData(self) -> None:
        self._bridge.clear_auto_filter(sheet=self.Name)

    def ResetAllPageBreaks(self) -> None:
        self._bridge.reset_all_page_breaks(sheet=self.Name)

    def ExportAsFixedFormat(
        self,
        Type: int | str = 0,  # noqa: N803
        Filename: str | Path | None = None,  # noqa: N803
        Quality: int | str = 0,  # noqa: N803
        IncludeDocProperties: bool = True,  # noqa: N803
        IgnorePrintAreas: bool = False,  # noqa: N803
        From: int | None = None,  # noqa: N803
        To: int | None = None,  # noqa: N803
        OpenAfterPublish: bool = False,  # noqa: N803
        FixedFormatExtClassPtr: Any = None,  # noqa: N803
    ) -> None:
        com_export_as_fixed_format(
            self._bridge,
            sheets=[self.Name],
            print_what="active",
            Type=Type,
            Filename=Filename,
            Quality=Quality,
            IncludeDocProperties=IncludeDocProperties,
            IgnorePrintAreas=IgnorePrintAreas,
            From=From,
            To=To,
            OpenAfterPublish=OpenAfterPublish,
            FixedFormatExtClassPtr=FixedFormatExtClassPtr,
        )

    def PrintOut(
        self,
        From: int | None = None,  # noqa: N803
        To: int | None = None,  # noqa: N803
        Copies: int = 1,  # noqa: N803
        Preview: bool = False,  # noqa: N803
        ActivePrinter: str | None = None,  # noqa: N803
        PrintToFile: bool = False,  # noqa: N803
        Collate: bool = True,  # noqa: N803
        PrToFileName: str | Path | None = None,  # noqa: N803
        IgnorePrintAreas: bool = False,  # noqa: N803
    ) -> None:
        com_print_out(
            self._bridge,
            sheets=[self.Name],
            print_what="active",
            From=From,
            To=To,
            Copies=Copies,
            Preview=Preview,
            ActivePrinter=ActivePrinter,
            PrintToFile=PrintToFile,
            Collate=Collate,
            PrToFileName=PrToFileName,
            IgnorePrintAreas=IgnorePrintAreas,
        )

    def PrintPreview(
        self,
        EnableChanges: bool = True,  # noqa: N803
    ) -> None:
        com_print_preview(
            self._bridge,
            sheet=self.Name,
            EnableChanges=EnableChanges,
        )

    def Protect(
        self,
        Password: str | None = None,  # noqa: N803
        DrawingObjects: bool = True,  # noqa: N803
        Contents: bool = True,  # noqa: N803
        Scenarios: bool = True,  # noqa: N803
        UserInterfaceOnly: bool = False,  # noqa: N803
        AllowFormattingCells: bool = False,  # noqa: N803
        AllowFormattingColumns: bool = False,  # noqa: N803
        AllowFormattingRows: bool = False,  # noqa: N803
        AllowInsertingColumns: bool = False,  # noqa: N803
        AllowInsertingRows: bool = False,  # noqa: N803
        AllowInsertingHyperlinks: bool = False,  # noqa: N803
        AllowDeletingColumns: bool = False,  # noqa: N803
        AllowDeletingRows: bool = False,  # noqa: N803
        AllowSorting: bool = False,  # noqa: N803
        AllowFiltering: bool = False,  # noqa: N803
        AllowUsingPivotTables: bool = False,  # noqa: N803
    ) -> None:
        del UserInterfaceOnly
        self._bridge.protect_sheet(
            sheet=self.Name,
            password=Password,
            objects=bool(DrawingObjects),
            scenarios=bool(Scenarios),
            protect_contents=bool(Contents),
            allow_format_cells=bool(AllowFormattingCells),
            allow_format_columns=bool(AllowFormattingColumns),
            allow_format_rows=bool(AllowFormattingRows),
            allow_insert_columns=bool(AllowInsertingColumns),
            allow_insert_rows=bool(AllowInsertingRows),
            allow_insert_hyperlinks=bool(AllowInsertingHyperlinks),
            allow_delete_columns=bool(AllowDeletingColumns),
            allow_delete_rows=bool(AllowDeletingRows),
            allow_sort=bool(AllowSorting),
            allow_auto_filter=bool(AllowFiltering),
            allow_pivot_tables=bool(AllowUsingPivotTables),
        )

    def Unprotect(self, Password: str | None = None) -> None:  # noqa: N803
        self._bridge.unprotect_sheet(password=Password, sheet=self.Name)

    @property
    def ProtectContents(self) -> bool:
        st = self._bridge.get_protection_status(self.Name)
        sp = st.get("sheet_protection")
        return bool(sp and sp.get("sheet"))

    def Calculate(self) -> None:
        self._bridge.recalculate()

    def Activate(self) -> None:
        self._bridge.set_active_sheet(self.Name)

    def Select(self) -> None:
        self.Activate()

    def Delete(self) -> None:
        self._bridge.delete_sheet(self.Name)

    def Move(
        self,
        Before: Worksheet | None = None,  # noqa: N803
        After: Worksheet | None = None,  # noqa: N803
    ) -> None:
        cur_idx0 = self.Index - 1
        names = self._bridge.sheet_names()
        if Before is not None:
            target_idx0 = Before.Index - 1
            dest_idx0 = target_idx0 - 1 if cur_idx0 < target_idx0 else target_idx0
        elif After is not None:
            target_idx0 = After.Index - 1
            dest_idx0 = target_idx0 if cur_idx0 < target_idx0 else target_idx0 + 1
        else:
            dest_idx0 = len(names) - 1
        dest_idx0 = max(0, min(len(names) - 1, dest_idx0))
        self._bridge.move_sheet(dest_idx0, sheet=self.Name)

    def Copy(
        self,
        Before: Worksheet | None = None,  # noqa: N803
        After: Worksheet | None = None,  # noqa: N803
    ) -> Worksheet:
        new_name = self._bridge.duplicate_sheet(self.Name, switch=False)
        copied = Worksheet(self._bridge, new_name, workbook=self._workbook)
        if Before is not None or After is not None:
            copied.Move(Before=Before, After=After)
        return copied

    def __eq__(self, other: object) -> bool:
        if not isinstance(other, Worksheet):
            return False
        return self._bridge is other._bridge and self.Name.lower() == other.Name.lower()

    def __repr__(self) -> str:
        return f"<Worksheet {self.Name!r}>"


class Worksheets:
    """COM-style 1-based and case-insensitive name-indexed ``Worksheets`` / ``Sheets``."""

    def __init__(self, bridge: WorkbookBridge, *, workbook: Any = None) -> None:
        self._bridge = bridge
        self._workbook = workbook

    @property
    def Count(self) -> int:
        return len(self._bridge.sheet_names())

    def Add(
        self,
        Before: Worksheet | None = None,  # noqa: N803
        After: Worksheet | None = None,  # noqa: N803
        Count: int = 1,  # noqa: N803
        Type: Any = None,  # noqa: N803
    ) -> Worksheet:
        del Type
        last_ws: Worksheet | None = None
        for _ in range(max(1, int(Count))):
            name = self._bridge.add_sheet(None, switch=True)
            ws = Worksheet(self._bridge, name, workbook=self._workbook)
            if Before is not None or After is not None:
                ws.Move(Before=Before, After=After)
                ws.Activate()
            last_ws = ws
        assert last_ws is not None
        return last_ws

    def Item(self, key: int | str) -> Worksheet:
        names = self._bridge.sheet_names()
        if isinstance(key, int):
            if key < 1 or key > len(names):
                raise IndexError(f"Worksheet index out of range (1-based): {key}")
            return Worksheet(self._bridge, names[key - 1], workbook=self._workbook)
        low = str(key).lower()
        for nm in names:
            if nm.lower() == low:
                return Worksheet(self._bridge, nm, workbook=self._workbook)
        raise KeyError(f"Worksheet not found: {key!r}")

    def __call__(self, key: int | str) -> Worksheet:
        return self.Item(key)

    def __getitem__(self, key: int | str) -> Worksheet:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count

    def __iter__(self):
        for nm in self._bridge.sheet_names():
            yield Worksheet(self._bridge, nm, workbook=self._workbook)


Sheets = Worksheets
