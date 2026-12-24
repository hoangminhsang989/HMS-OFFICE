"""Out-of-process and in-process Win32 IDispatch COM server for HMS-ECELL.

Exposes the live Python automation object model (`HMSExcel.Application`) with a
TypeLib-backed dynamic policy (``TypeLibDynamicPolicy``, returning a real
``ITypeInfo`` from ``hms_excel.tlb`` so PowerShell dot-notation and .NET RCWs
bind seamlessly) without disturbing Microsoft Office's ``Excel.Application``.
"""

from __future__ import annotations

import ctypes
import datetime as dt
import os
from pathlib import Path
import sys
import threading
import uuid
from typing import Any

import pythoncom
import pywintypes
import win32api
import win32com.server.factory
import win32com.server.policy
import win32com.server.util
import winerror
from win32com.server.exception import COMException

from hms_excel.spec_loader import resolve_resource_path

from .application import Application, Pane, Panes, Window, Windows
from .typelib_builder import interface_dispid_map, interface_name_for_type
from .objects import (
    AutoFilterObj,
    Border,
    Borders,
    Chart,
    ChartAxes,
    ChartAxisObj,
    ChartAxisTitle,
    ChartTitleObj,
    ChartTickLabels,
    ChartObject,
    ChartObjects,
    ChartSeriesCollection,
    ChartSeriesObj,
    CustomView,
    CustomViews,
    DisplayFormatFont,
    DisplayFormatInterior,
    DisplayFormatObj,
    Font,
    FormatCondition,
    FormatConditions,
    Interior,
    ListColumn,
    ListColumns,
    ListObject,
    ListObjects,
    ListRow,
    ListRows,
    Name,
    Names,
    PageSetup,
    PivotCalculatedItems,
    PivotField,
    PivotFields,
    PivotFilters,
    PivotItem,
    PivotItems,
    PivotLayout,
    PivotTable,
    PivotTables,
    Shape,
    Shapes,
    SparklineGroupObj,
    SparklineGroups,
    SparklineObj,
    Tab,
    Validation,
    WorkbookQueries,
    WorkbookQueryObj,
    WorksheetFunction,
)
from .range_obj import Areas, Range, RangeAxes
from .workbook import Workbook, Workbooks
from .worksheet import Sheets, Worksheet, Worksheets

CLSID_HMS_EXCEL_APP = "{B7C8D210-9F4A-4C7B-8E21-52B19F10A001}"
PROGID_HMS_EXCEL_APP = "HMSExcel.Application"
PROGID_HMS_EXCEL_APP_VER = "HMSExcel.Application.1"
COM_APP_DESC = "HMS-ECELL Spreadsheet Application"

_WRAPPABLE_TYPES = (
    Application,
    Workbook,
    Workbooks,
    Worksheet,
    Worksheets,
    Sheets,
    Range,
    RangeAxes,
    Areas,
    Font,
    Interior,
    Borders,
    Border,
    PageSetup,
    Tab,
    Name,
    Names,
    Window,
    Windows,
    Pane,
    Panes,
    CustomView,
    CustomViews,
    WorksheetFunction,
    ListObjects,
    ListObject,
    ListColumns,
    ListColumn,
    ListRows,
    ListRow,
    ChartObjects,
    ChartObject,
    Chart,
    ChartSeriesCollection,
    ChartSeriesObj,
    ChartAxes,
    ChartAxisObj,
    ChartAxisTitle,
    ChartTitleObj,
    ChartTickLabels,
    PivotLayout,
    Shapes,
    Shape,
    PivotTables,
    PivotTable,
    PivotFields,
    PivotField,
    PivotItems,
    PivotItem,
    PivotFilters,
    PivotCalculatedItems,
    AutoFilterObj,
    FormatCondition,
    FormatConditions,
    Validation,
    DisplayFormatObj,
    DisplayFormatInterior,
    DisplayFormatFont,
    SparklineGroups,
    SparklineGroupObj,
    SparklineObj,
    WorkbookQueries,
    WorkbookQueryObj,
)
WRAPPABLE_TYPES = _WRAPPABLE_TYPES

_TYPELIB_LOCK = threading.Lock()
_CACHED_TYPELIB: Any | None = None
_CACHED_TYPELIB_FAILED = False
_CACHED_TYPEINFOS: dict[str, Any] = {}
_TYPELIB_INDEXED = False
_CACHED_DISPID_MAPS: dict[type[Any], tuple[dict[str, int], dict[int, str]]] = {}


def resolve_bundled_typelib_path() -> Path | None:
    """Locate ``hms_excel.tlb`` across env override, bundle resources, or repo ``bin/``."""
    env_p = os.environ.get("HMS_EXCEL_TYPELIB_PATH", "").strip()
    if env_p:
        p = Path(env_p)
        if p.is_file():
            return p.resolve()
    res = resolve_resource_path("hms_excel/bin/hms_excel.tlb")
    if res is not None and res.is_file():
        return res
    repo_cand = Path(__file__).resolve().parents[1] / "bin" / "hms_excel.tlb"
    if repo_cand.is_file():
        return repo_cand
    return None


def _get_typeinfo_for_class(target_cls: type[Any]) -> Any | None:
    global _CACHED_TYPELIB, _CACHED_TYPELIB_FAILED, _TYPELIB_INDEXED
    iface_name = interface_name_for_type(target_cls)
    with _TYPELIB_LOCK:
        cached = _CACHED_TYPEINFOS.get(iface_name)
        if cached is not None:
            return cached
        if _TYPELIB_INDEXED:
            return None
        if _CACHED_TYPELIB is None:
            tlb_path = resolve_bundled_typelib_path()
            if tlb_path is None:
                return None
            if _CACHED_TYPELIB_FAILED:
                return None
            try:
                _CACHED_TYPELIB = pythoncom.LoadTypeLib(str(tlb_path))
                _CACHED_TYPELIB_FAILED = False
            except Exception:
                _CACHED_TYPELIB_FAILED = True
                return None
        try:
            count = int(_CACHED_TYPELIB.GetTypeInfoCount())
            for idx in range(count):
                ti = _CACHED_TYPELIB.GetTypeInfo(idx)
                doc_name = str(ti.GetDocumentation(-1)[0])
                _CACHED_TYPEINFOS.setdefault(doc_name, ti)
            _TYPELIB_INDEXED = True
        except Exception:
            return None
        return _CACHED_TYPEINFOS.get(iface_name)


def _get_dispid_maps(target_cls: type[Any]) -> tuple[dict[str, int], dict[int, str]]:
    with _TYPELIB_LOCK:
        cached = _CACHED_DISPID_MAPS.get(target_cls)
        if cached is not None:
            return cached
        maps = interface_dispid_map(target_cls)
        _CACHED_DISPID_MAPS[target_cls] = maps
        return maps

_ACTIVE_COM_APPS: set[int] = set()
_ACTIVE_COM_LOCK = threading.Lock()


def _is_com_missing(val: Any) -> bool:
    return val is pythoncom.Missing or val is pythoncom.Empty


def _from_com_value(val: Any) -> Any:
    if isinstance(val, ComDispatchWrapper):
        return val.target
    if isinstance(val, tuple):
        return [_from_com_value(v) for v in val]
    if isinstance(val, list):
        return [_from_com_value(v) for v in val]
    if hasattr(val, "Format") and type(val).__name__.lower().endswith("time"):
        try:
            return dt.datetime(
                val.year,
                val.month,
                val.day,
                getattr(val, "hour", 0),
                getattr(val, "minute", 0),
                getattr(val, "second", 0),
            )
        except Exception:
            return val
    # Check in-process COM wrapper identity
    try:
        unwrapped = win32com.server.util.unwrap(val)
        if isinstance(unwrapped, ComDispatchWrapper):
            return unwrapped.target
    except Exception:
        pass
    return val


def _to_com_value(
    val: Any,
    *,
    owner_app: Application | None = None,
    on_quit: Any = None,
) -> Any:
    if val is None or isinstance(val, (bool, str)):
        return val
    if isinstance(val, int):
        return int(val)
    if isinstance(val, float):
        return float(val)
    if isinstance(val, dt.datetime):
        try:
            return pywintypes.Time(val)
        except Exception:
            return val.isoformat()
    if isinstance(val, dt.date):
        try:
            return pywintypes.Time(dt.datetime(val.year, val.month, val.day))
        except Exception:
            return val.isoformat()
    if isinstance(val, (list, tuple)):
        return [
            _to_com_value(item, owner_app=owner_app, on_quit=on_quit) for item in val
        ]
    if isinstance(val, _WRAPPABLE_TYPES):
        wrapper = ComDispatchWrapper(val, owner_app=owner_app, on_quit=on_quit)
        return win32com.server.util.wrap(wrapper, usePolicy=TypeLibDynamicPolicy)
    return val


class TypeLibDynamicPolicy(win32com.server.policy.DynamicPolicy):
    """Dynamic IDispatch policy backed by ``hms_excel.tlb`` ``ITypeInfo`` + deterministic DISPIDs."""

    def _wrap_(self, object: Any) -> None:
        super()._wrap_(object)
        target_cls = type(getattr(object, "target", object))
        name_to_id, id_to_name = _get_dispid_maps(target_cls)
        self._name_to_dispid_.update(name_to_id)
        self._dyn_dispid_to_name_.update(id_to_name)
        max_id = max((k for k in self._dyn_dispid_to_name_ if k >= 1000), default=999)
        self._next_dynamic_ = max(self._next_dynamic_, max_id + 1)

    def _GetTypeInfoCount_(self) -> int:
        target_cls = type(getattr(self._obj_, "target", self._obj_))
        return 1 if _get_typeinfo_for_class(target_cls) is not None else 0

    def _GetTypeInfo_(self, index: int, lcid: int) -> tuple[int, Any]:
        del lcid
        if index != 0:
            raise COMException(scode=winerror.DISP_E_BADINDEX)
        target_cls = type(getattr(self._obj_, "target", self._obj_))
        ti = _get_typeinfo_for_class(target_cls)
        if ti is None:
            raise COMException(scode=winerror.DISP_E_BADINDEX)
        return 0, ti


class ComDispatchWrapper:
    """Late-bound COM IDispatch adapter over any HMS-ECELL automation object."""

    _reg_policy_spec_ = "hms_excel.automation.com_server.TypeLibDynamicPolicy"
    _public_methods_: list[str] = []

    def __init__(
        self,
        target: Any,
        *,
        owner_app: Application | None = None,
        on_quit: Any = None,
    ) -> None:
        self._target = target
        self._owner_app = target if isinstance(target, Application) else owner_app
        self._on_quit = on_quit
        self._member_lookup: dict[str, str] | None = None

    @property
    def target(self) -> Any:
        return self._target

    def _resolve_attr_name(self, name: str) -> str | None:
        if hasattr(self._target, name):
            return name
        if self._member_lookup is None:
            lookup: dict[str, str] = {}
            for attr in dir(self._target):
                if not attr.startswith("_"):
                    lookup.setdefault(attr.lower(), attr)
            self._member_lookup = lookup
        return self._member_lookup.get(name.lower())

    def _convert_call_args(self, args: tuple[Any, ...]) -> list[Any]:
        converted = [_from_com_value(a) for a in args]
        while converted and _is_com_missing(converted[-1]):
            converted.pop()
        return [None if _is_com_missing(a) else a for a in converted]

    def _invoke_callable(self, fn: Any, raw_args: tuple[Any, ...]) -> Any:
        cargs = self._convert_call_args(raw_args)
        return fn(*cargs)

    def _dynamic_(self, name: str, lcid: int, wFlags: int, args: tuple[Any, ...]) -> Any:
        del lcid
        is_put = bool(
            wFlags & (pythoncom.DISPATCH_PROPERTYPUT | pythoncom.DISPATCH_PROPERTYPUTREF)
        )
        is_get = bool(wFlags & pythoncom.DISPATCH_PROPERTYGET)
        is_method = bool(wFlags & pythoncom.DISPATCH_METHOD)

        if name == "_NewEnum":
            try:
                items = [
                    _to_com_value(
                        item, owner_app=self._owner_app, on_quit=self._on_quit
                    )
                    for item in self._target
                ]
                return win32com.server.util.NewEnum(items)
            except TypeError as exc:
                raise COMException(
                    scode=winerror.DISP_E_MEMBERNOTFOUND, desc=str(exc)
                ) from exc

        if name == "_value_":
            if is_put:
                if not args:
                    raise COMException(
                        scode=winerror.DISP_E_BADPARAMCOUNT,
                        desc="Missing value argument",
                    )
                rhs = _from_com_value(args[-1])
                indices = args[:-1]
                target_obj = (
                    self._invoke_callable(self._target, indices)
                    if indices and callable(self._target)
                    else self._target
                )
                if hasattr(target_obj, "Value"):
                    target_obj.Value = rhs
                    return None
                raise COMException(
                    scode=winerror.DISP_E_MEMBERNOTFOUND,
                    desc="Object has no writable default Value",
                )
            if callable(self._target) and (args or not hasattr(self._target, "Value")):
                res = self._invoke_callable(self._target, args)
                return _to_com_value(
                    res, owner_app=self._owner_app, on_quit=self._on_quit
                )
            if hasattr(self._target, "Value"):
                return _to_com_value(
                    self._target.Value,
                    owner_app=self._owner_app,
                    on_quit=self._on_quit,
                )
            raise COMException(
                scode=winerror.DISP_E_MEMBERNOTFOUND,
                desc="Object has no default value",
            )

        attr_name = self._resolve_attr_name(name)
        if attr_name is None:
            raise COMException(
                scode=winerror.DISP_E_MEMBERNOTFOUND,
                desc=f"Unknown member: {name}",
            )

        if is_put:
            if not args:
                raise COMException(
                    scode=winerror.DISP_E_BADPARAMCOUNT,
                    desc=f"Missing RHS for property put: {attr_name}",
                )
            rhs = _from_com_value(args[-1])
            if len(args) == 1:
                setattr(self._target, attr_name, rhs)
                return None
            member = getattr(self._target, attr_name)
            indexed = self._invoke_callable(member, args[:-1])
            if hasattr(indexed, "Value"):
                indexed.Value = rhs
                return None
            raise COMException(
                scode=winerror.DISP_E_MEMBERNOTFOUND,
                desc=f"Indexed property {attr_name} is not writable",
            )

        member = getattr(self._target, attr_name)
        if callable(member) and not isinstance(member, _WRAPPABLE_TYPES):
            if is_get and not is_method and not args and attr_name not in {
                "Range",
                "Rows",
                "Columns",
                "Item",
                "Offset",
                "Resize",
                "PivotItems",
                "CalculatedItems",
                "SeriesCollection",
                "Axes",
            }:
                raise COMException(
                    scode=winerror.DISP_E_MEMBERNOTFOUND,
                    desc=f"{attr_name} is a method",
                )
            if attr_name == "Quit" and isinstance(self._target, Application):
                member()
                if callable(self._on_quit):
                    self._on_quit()
                return None
            res = self._invoke_callable(member, args)
            return _to_com_value(
                res, owner_app=self._owner_app, on_quit=self._on_quit
            )

        if args and callable(member):
            res = self._invoke_callable(member, args)
            return _to_com_value(
                res, owner_app=self._owner_app, on_quit=self._on_quit
            )

        return _to_com_value(
            member, owner_app=self._owner_app, on_quit=self._on_quit
        )


_LOCAL_SERVER_THREAD_ID: int | None = None


def _register_com_app(app_id: int) -> None:
    with _ACTIVE_COM_LOCK:
        _ACTIVE_COM_APPS.add(app_id)


def _post_quit_if_last_app(app_id: int) -> None:
    with _ACTIVE_COM_LOCK:
        _ACTIVE_COM_APPS.discard(app_id)
        remaining = len(_ACTIVE_COM_APPS)
    tid = _LOCAL_SERVER_THREAD_ID
    if tid is not None and remaining == 0:
        # Defer WM_QUIT slightly so the Quit() RPC response and final Release() complete cleanly.
        def _send() -> None:
            ctypes.windll.user32.PostThreadMessageW(int(tid), 0x0012, 0, 0)

        t = threading.Timer(0.08, _send)
        t.daemon = True
        t.start()


class ComExcelApplication(ComDispatchWrapper):
    """COM LocalServer / CoCreateInstance root class implementing ``HMSExcel.Application``."""

    _reg_clsid_ = CLSID_HMS_EXCEL_APP
    _reg_progid_ = PROGID_HMS_EXCEL_APP
    _reg_verprogid_ = PROGID_HMS_EXCEL_APP_VER
    _reg_desc_ = COM_APP_DESC
    _reg_clsctx_ = pythoncom.CLSCTX_LOCAL_SERVER
    _reg_policy_spec_ = "hms_excel.automation.com_server.TypeLibDynamicPolicy"

    def __init__(self) -> None:
        app = Application()
        app_id = id(self)
        _register_com_app(app_id)
        super().__init__(
            app,
            owner_app=app,
            on_quit=lambda aid=app_id: _post_quit_if_last_app(aid),
        )


def make_inproc_dispatch_app() -> Any:
    """Create a live COM ``IDispatch`` proxy wrapping ``ComExcelApplication`` in-process."""
    import win32com.client

    com_obj = ComExcelApplication()
    unk = win32com.server.util.wrap(com_obj, usePolicy=TypeLibDynamicPolicy)
    return win32com.client.Dispatch(unk)


def run_com_local_server(clsid: str = CLSID_HMS_EXCEL_APP) -> int:
    """Host ``HMSExcel.Application`` out-of-process COM class factory until ``Quit()``."""
    global _LOCAL_SERVER_THREAD_ID
    tid = int(win32api.GetCurrentThreadId())
    _LOCAL_SERVER_THREAD_ID = tid
    pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)

    factory_infos: list[tuple[Any, int]] = []
    ready_file = os.environ.get("HMS_EXCEL_COM_READY_FILE")
    try:
        # Try registry-backed PyFactory first; fall back cleanly to direct policy factory
        try:
            factory_infos = win32com.server.factory.RegisterClassFactories([clsid])
        except Exception:
            iid_clsid = pywintypes.IID(clsid)
            factory = pythoncom.MakePyFactory(str(clsid))
            reg_id = pythoncom.CoRegisterClassObject(
                iid_clsid,
                factory,
                pythoncom.CLSCTX_LOCAL_SERVER,
                pythoncom.REGCLS_MULTIPLEUSE | pythoncom.REGCLS_SUSPENDED,
            )
            factory_infos = [(factory, reg_id)]

        pythoncom.EnableQuitMessage(tid)
        pythoncom.CoResumeClassObjects()

        if ready_file:
            from pathlib import Path

            Path(ready_file).write_text(f"READY {clsid} {os.getpid()}\n", encoding="utf-8")

        pythoncom.PumpMessages()
        return 0
    finally:
        _LOCAL_SERVER_THREAD_ID = None
        if factory_infos:
            try:
                win32com.server.factory.RevokeClassFactories(factory_infos)
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _parse_embedded_clsid(argv: list[str] | None = None) -> str:
    args = list(sys.argv[1:] if argv is None else argv)
    for arg in args:
        s = arg.strip()
        if s.startswith("{") and s.endswith("}"):
            try:
                uuid.UUID(s)
                return s
            except ValueError:
                pass
    return CLSID_HMS_EXCEL_APP
