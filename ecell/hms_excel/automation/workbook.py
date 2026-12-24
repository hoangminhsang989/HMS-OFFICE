"""COM-style ``Workbook`` and ``Workbooks`` collection for HMS-ECELL automation."""

from __future__ import annotations

from pathlib import Path
from typing import TYPE_CHECKING, Any

from ._print_helpers import (
    com_export_as_fixed_format,
    com_print_out,
    com_print_preview,
)
from .objects import CustomViews, Names, WorkbookQueries
from .worksheet import Sheets, Worksheet, Worksheets

if TYPE_CHECKING:
    from hms_excel.bridge import WorkbookBridge


class Workbook:
    """COM-style ``Workbook`` wrapper over a ``WorkbookBridge`` instance."""

    def __init__(
        self,
        bridge: WorkbookBridge | None = None,
        *,
        application: Any = None,
        name: str | None = None,
    ) -> None:
        if bridge is None:
            from hms_excel.bridge import WorkbookBridge as _WorkbookBridge

            bridge = _WorkbookBridge()
        self._bridge = bridge
        self._application = application
        self._fallback_name = name or "Book1"

    @property
    def Name(self) -> str:
        fp = self._bridge.current_file_path
        if fp:
            return Path(fp).name
        return self._fallback_name

    @property
    def FullName(self) -> str:
        fp = self._bridge.current_file_path
        return str(fp) if fp else self.Name

    @property
    def Path(self) -> str:
        fp = self._bridge.current_file_path
        return str(Path(fp).parent) if fp else ""

    @property
    def Saved(self) -> bool:
        return not self._bridge.is_dirty

    @Saved.setter
    def Saved(self, value: bool) -> None:
        self._bridge._set_dirty(not bool(value))

    @property
    def Worksheets(self) -> Worksheets:
        return Worksheets(self._bridge, workbook=self)

    @property
    def Sheets(self) -> Sheets:
        return Sheets(self._bridge, workbook=self)

    @property
    def ActiveSheet(self) -> Worksheet:
        return Worksheet(self._bridge, self._bridge.active_sheet(), workbook=self)

    @property
    def Names(self) -> Names:
        return Names(self._bridge, scope=None)

    @property
    def CustomViews(self) -> CustomViews:
        return CustomViews(self._bridge, workbook=self)

    @property
    def Queries(self) -> WorkbookQueries:
        return WorkbookQueries(self._bridge)

    @property
    def Windows(self) -> Any:
        from .application import Windows

        if self._application is not None:
            return Windows(self._application, workbook=self)
        return ()

    def NewWindow(self) -> Any:
        if self._application is not None:
            return self._application._add_window_for_workbook(self)
        raise RuntimeError("Workbook is not attached to an Application")

    def Protect(
        self,
        Password: str | None = None,  # noqa: N803
        Structure: bool = True,  # noqa: N803
        Windows: bool = False,  # noqa: N803
    ) -> None:
        self._bridge.protect_workbook(
            password=Password,
            lock_structure=bool(Structure),
            lock_windows=bool(Windows),
        )

    def Unprotect(self, Password: str | None = None) -> None:  # noqa: N803
        self._bridge.unprotect_workbook(password=Password)

    @property
    def ProtectStructure(self) -> bool:
        st = self._bridge.get_protection_status()
        wp = st.get("workbook_protection")
        return bool(wp and wp.get("lock_structure"))

    @property
    def ProtectWindows(self) -> bool:
        st = self._bridge.get_protection_status()
        wp = st.get("workbook_protection")
        return bool(wp and wp.get("lock_windows"))

    def Calculate(self) -> None:
        self._bridge.recalculate()

    def Save(self) -> None:
        if not self._bridge.current_file_path:
            raise ValueError("Workbook has no file path; use SaveAs(Filename)")
        self._bridge.save_file(self._bridge.current_file_path)

    def SaveAs(
        self,
        Filename: str | Path,  # noqa: N803
        FileFormat: int | str | None = None,  # noqa: N803
        Password: str | None = None,  # noqa: N803
    ) -> None:
        path_str = str(Filename)
        fmt_map = {
            50: ".xlsb",   # xlExcel12
            51: ".xlsx",   # xlOpenXMLWorkbook
            52: ".xlsm",   # xlOpenXMLWorkbookMacroEnabled
            56: ".xls",    # xlExcel8
            6: ".csv",     # xlCSV
            62: ".csv",    # xlCSVUTF8
        }
        p = Path(path_str)
        if not p.suffix and isinstance(FileFormat, int) and FileFormat in fmt_map:
            path_str = str(p.with_suffix(fmt_map[FileFormat]))
        if Password is not None:
            self._bridge.save_file(path_str, password=Password)
        else:
            self._bridge.save_file(path_str)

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
            sheets=None,
            print_what="workbook",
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
            sheets=None,
            print_what="workbook",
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
            sheet=None,
            EnableChanges=EnableChanges,
        )

    def Activate(self) -> None:
        if self._application is not None:
            self._application._set_active_workbook(self)

    def Close(
        self,
        SaveChanges: bool | None = None,  # noqa: N803
        Filename: str | Path | None = None,  # noqa: N803
    ) -> None:
        if SaveChanges:
            if Filename is not None:
                self.SaveAs(Filename)
            elif self._bridge.current_file_path:
                self.Save()
        if self._application is not None:
            self._application._remove_workbook(self)

    def __repr__(self) -> str:
        return f"<Workbook {self.Name!r}>"


class Workbooks:
    """COM-style multi-workbook ``Application.Workbooks`` collection."""

    def __init__(self, application: Any) -> None:
        self._application = application

    @property
    def Count(self) -> int:
        return len(self._application._workbooks)

    def Add(self, Template: Any = None) -> Workbook:  # noqa: N803
        del Template
        from hms_excel.bridge import WorkbookBridge

        idx = self._application._next_book_number()
        wb = Workbook(
            WorkbookBridge(),
            application=self._application,
            name=f"Book{idx}",
        )
        self._application._register_workbook(wb, activate=True)
        return wb

    def Open(
        self,
        Filename: str | Path,  # noqa: N803
        UpdateLinks: Any = None,  # noqa: N803
        ReadOnly: bool = False,  # noqa: N803
        Format: Any = None,  # noqa: N803
        Password: str | None = None,  # noqa: N803
    ) -> Workbook:
        del UpdateLinks, ReadOnly, Format
        from hms_excel.bridge import WorkbookBridge

        bridge = WorkbookBridge()
        bridge.open_file(str(Filename), password=Password)
        wb = Workbook(bridge, application=self._application, name=Path(Filename).name)
        self._application._register_workbook(wb, activate=True)
        return wb

    def Close(self) -> None:
        for wb in list(self._application._workbooks):
            wb.Close(SaveChanges=False)

    def Item(self, key: int | str) -> Workbook:
        books = self._application._workbooks
        if isinstance(key, int):
            if key < 1 or key > len(books):
                raise IndexError(f"Workbook index out of range (1-based): {key}")
            return books[key - 1]
        low = str(key).lower()
        for wb in books:
            if wb.Name.lower() == low or wb.FullName.lower() == low:
                return wb
        raise KeyError(f"Workbook not found: {key!r}")

    def __call__(self, key: int | str) -> Workbook:
        return self.Item(key)

    def __getitem__(self, key: int | str) -> Workbook:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count

    def __iter__(self):
        return iter(list(self._application._workbooks))
