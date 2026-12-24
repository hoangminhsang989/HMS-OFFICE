"""Pure Win32 COM TypeLib (``.tlb``) builder for ``HMSExcel.Application``.

Uses Windows inbox ``oleaut32.dll`` (``CreateTypeLib2`` / ``LoadTypeLib``) with
zero external SDK or MIDL dependencies so PowerShell and .NET COM RCWs receive a
valid ``ITypeInfo`` (``GetTypeInfoCount() == 1``) matching every automation class.
"""

from __future__ import annotations

from dataclasses import dataclass
import ctypes
from ctypes import wintypes as wt
import inspect
import os
from pathlib import Path
import sys
from typing import Any
import uuid

TYPELIB_GUID = "{B7C8D210-9F4A-4C7B-8E21-52B19F10A0FF}"
TYPELIB_VERSION = (1, 0)
TYPELIB_NAME = "HMSExcel"
TYPELIB_DOC = "HMS-ECELL Spreadsheet 16.0 Object Library"

_DISPID_VALUE = 0
_DISPID_NEWENUM = -4

_SYS_WIN64 = 3
_TKIND_ENUM = 0
_TKIND_DISPATCH = 4
_TKIND_COCLASS = 5
_VAR_CONST = 2
_TYPEFLAG_FCANCREATE = 0x0002
_TYPEFLAG_FDISPATCHABLE = 0x1000
_IMPLTYPEFLAG_FDEFAULT = 0x0001
_FUNC_DISPATCH = 4
_INVOKE_FUNC = 1
_INVOKE_PROPERTYGET = 2
_INVOKE_PROPERTYPUT = 4
_CC_STDCALL = 4
_VT_I4 = 3
_VT_R8 = 5
_VT_BSTR = 8
_VT_DISPATCH = 9
_VT_BOOL = 11
_VT_VARIANT = 12
_VT_UNKNOWN = 13
_VT_VOID = 24
_PARAMFLAG_FIN = 0x0001
_PARAMFLAG_FOPT = 0x0010

# Members invoked as parameterized properties ([propget]) in Excel COM.
# Note: Range.Cells is exposed as a 0-arg [propget] matching Excel so `$rng.Cells.Count`
# and `$rng.Cells.Address()` work in PowerShell while `$rng.Cells(r, c)` uses DISPID_VALUE.
_PARAM_PROPERTY_NAMES: frozenset[str] = frozenset(
    {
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
    }
)


@dataclass(frozen=True, slots=True)
class MemberSpec:
    """One COM dispinterface member descriptor with deterministic DISPID."""

    name: str
    memid: int
    invkinds: tuple[int, ...]
    required_params: int = 0
    optional_params: int = 0
    return_vt: int = _VT_VARIANT
    param_names: tuple[str, ...] = ()


class _GUID(ctypes.Structure):
    _fields_ = [
        ("Data1", ctypes.c_uint32),
        ("Data2", ctypes.c_uint16),
        ("Data3", ctypes.c_uint16),
        ("Data4", ctypes.c_ubyte * 8),
    ]


class _TYPEDESC_U(ctypes.Union):
    _fields_ = [
        ("lptdesc", ctypes.c_void_p),
        ("lpadesc", ctypes.c_void_p),
        ("hreftype", ctypes.c_uint32),
    ]


class _TYPEDESC(ctypes.Structure):
    _fields_ = [("u", _TYPEDESC_U), ("vt", ctypes.c_uint16)]


class _PARAMDESC(ctypes.Structure):
    _fields_ = [("pparamdescex", ctypes.c_void_p), ("wParamFlags", ctypes.c_uint16)]


class _ELEMDESC(ctypes.Structure):
    _fields_ = [("tdesc", _TYPEDESC), ("paramdesc", _PARAMDESC)]


class _FUNCDESC(ctypes.Structure):
    _fields_ = [
        ("memid", ctypes.c_int32),
        ("lprgscode", ctypes.c_void_p),
        ("lprgelemdescParam", ctypes.POINTER(_ELEMDESC)),
        ("funckind", ctypes.c_int32),
        ("invkind", ctypes.c_int32),
        ("callconv", ctypes.c_int32),
        ("cParams", ctypes.c_int16),
        ("cParamsOpt", ctypes.c_int16),
        ("oVft", ctypes.c_int16),
        ("cScodes", ctypes.c_int16),
        ("elemdescFunc", _ELEMDESC),
        ("wFuncFlags", ctypes.c_uint16),
    ]


class _VARIANT_U(ctypes.Union):
    _fields_ = [
        ("lVal", ctypes.c_int32),
        ("llVal", ctypes.c_int64),
        ("_pad", ctypes.c_uint8 * 16),
    ]


class _VARIANT(ctypes.Structure):
    _fields_ = [
        ("vt", ctypes.c_uint16),
        ("wReserved1", ctypes.c_uint16),
        ("wReserved2", ctypes.c_uint16),
        ("wReserved3", ctypes.c_uint16),
        ("u", _VARIANT_U),
    ]


class _VARDESC_U(ctypes.Union):
    _fields_ = [("oInst", ctypes.c_uint32), ("lpvarValue", ctypes.POINTER(_VARIANT))]


class _VARDESC(ctypes.Structure):
    _fields_ = [
        ("memid", ctypes.c_int32),
        ("lpstrSchema", ctypes.c_void_p),
        ("u", _VARDESC_U),
        ("elemdescVar", _ELEMDESC),
        ("wVarFlags", ctypes.c_uint16),
        ("varkind", ctypes.c_int32),
    ]


def _to_guid(guid_str: str) -> _GUID:
    return _GUID.from_buffer_copy(uuid.UUID(guid_str).bytes_le)


def interface_guid(iface_name: str) -> str:
    """Return a stable COM IID for a named automation dispinterface."""
    u = uuid.uuid5(uuid.UUID(TYPELIB_GUID), f"iface:{iface_name}")
    return "{" + str(u).upper() + "}"


def enum_guid(enum_name: str) -> str:
    """Return a stable COM GUID for a named ``TKIND_ENUM`` typeinfo."""
    u = uuid.uuid5(uuid.UUID(TYPELIB_GUID), f"enum:{enum_name}")
    return "{" + str(u).upper() + "}"


def interface_name_for_type(target_cls: type[Any]) -> str:
    """Map an automation wrapper class to its canonical COM TypeLib dispinterface name."""
    name = target_cls.__name__
    if name in ("Application", "Workbook", "Worksheet"):
        return f"_{name}"
    return name


def _ret_vt_for_annotation(ann: Any) -> int:
    if ann is inspect.Signature.empty or ann is Any:
        return _VT_VARIANT
    if ann is bool:
        return _VT_BOOL
    if ann is int:
        return _VT_I4
    if ann is float:
        return _VT_R8
    if ann is str:
        return _VT_BSTR
    s = str(ann).strip()
    if s in ("bool", "builtins.bool", "<class 'bool'>"):
        return _VT_BOOL
    if s in ("int", "builtins.int", "<class 'int'>"):
        return _VT_I4
    if s in ("float", "builtins.float", "<class 'float'>"):
        return _VT_R8
    if s in ("str", "builtins.str", "<class 'str'>"):
        return _VT_BSTR
    return _VT_VARIANT


def _inspect_callable_params(fn: Any) -> tuple[int, int, tuple[str, ...]]:
    try:
        sig = inspect.signature(fn)
    except (TypeError, ValueError):
        return 0, 8, tuple(f"arg{i + 1}" for i in range(8))

    req = 0
    opt = 0
    has_varargs = False
    pnames: list[str] = []
    for pname, param in sig.parameters.items():
        if pname in ("self", "cls"):
            continue
        if param.kind == inspect.Parameter.VAR_POSITIONAL:
            has_varargs = True
            continue
        if param.kind in (inspect.Parameter.VAR_KEYWORD, inspect.Parameter.KEYWORD_ONLY):
            continue
        pnames.append(pname)
        if param.default is inspect.Parameter.empty and opt == 0:
            req += 1
        else:
            opt += 1
    if has_varargs:
        extra = max(1, min(12, 8) - len(pnames))
        for _ in range(extra):
            pnames.append(f"arg{len(pnames) + 1}")
        opt += extra
    return req, opt, tuple(pnames)


def build_interface_members(target_cls: type[Any]) -> list[MemberSpec]:
    """Build deterministic COM TypeLib member specs + DISPIDs matching ``target_cls``."""
    specs: list[MemberSpec] = []
    used_names: set[str] = set()
    next_dispid = 1

    # 1. Collection indexer / Item on DISPID_VALUE = 0, or Range default Value proxy.
    if hasattr(target_cls, "Item"):
        item_fn = getattr(target_cls, "Item")
        req, opt, pnames = _inspect_callable_params(item_fn)
        specs.append(
            MemberSpec(
                name="Item",
                memid=_DISPID_VALUE,
                invkinds=(_INVOKE_PROPERTYGET,),
                required_params=req,
                optional_params=opt,
                return_vt=_VT_VARIANT,
                param_names=pnames,
            )
        )
        used_names.add("item")
    elif target_cls.__name__ == "Range":
        specs.append(
            MemberSpec(
                name="Item",
                memid=_DISPID_VALUE,
                invkinds=(_INVOKE_PROPERTYGET, _INVOKE_PROPERTYPUT),
                required_params=0,
                optional_params=2,
                return_vt=_VT_VARIANT,
                param_names=("RowIndex", "ColumnIndex"),
            )
        )
        used_names.add("item")

    # 2. Collection enumerator (_NewEnum = DISPID_NEWENUM = -4).
    if "__iter__" in target_cls.__dict__ or any(
        "__iter__" in base.__dict__ for base in target_cls.__mro__ if base is not object
    ):
        specs.append(
            MemberSpec(
                name="_NewEnum",
                memid=_DISPID_NEWENUM,
                invkinds=(_INVOKE_PROPERTYGET,),
                required_params=0,
                optional_params=0,
                return_vt=_VT_UNKNOWN,
                param_names=(),
            )
        )

    # 3. Walk public class properties, data descriptors, and methods in stable name order.
    attr_names: set[str] = set()
    for base in target_cls.__mro__:
        if base is object:
            continue
        for attr_name in base.__dict__:
            if not attr_name.startswith("_"):
                attr_names.add(attr_name)

    for attr_name in sorted(attr_names, key=str.lower):
        if attr_name.lower() in used_names:
            continue
        raw_desc = None
        for base in target_cls.__mro__:
            if attr_name in base.__dict__:
                raw_desc = base.__dict__[attr_name]
                break
        if raw_desc is None:
            continue

        used_names.add(attr_name.lower())
        memid = next_dispid
        next_dispid += 1

        if isinstance(raw_desc, property):
            invkinds = (_INVOKE_PROPERTYGET, _INVOKE_PROPERTYPUT) if raw_desc.fset is not None else (_INVOKE_PROPERTYGET,)
            specs.append(
                MemberSpec(
                    name=attr_name,
                    memid=memid,
                    invkinds=invkinds,
                    required_params=0,
                    optional_params=0,
                    return_vt=_VT_VARIANT,
                    param_names=(),
                )
            )
            continue

        if isinstance(raw_desc, (staticmethod, classmethod)):
            fn = raw_desc.__func__
            req, opt, pnames = _inspect_callable_params(fn)
            specs.append(
                MemberSpec(
                    name=attr_name,
                    memid=memid,
                    invkinds=(_INVOKE_FUNC,),
                    required_params=req,
                    optional_params=opt,
                    return_vt=_VT_VARIANT,
                    param_names=pnames,
                )
            )
            continue

        if callable(raw_desc):
            req, opt, pnames = _inspect_callable_params(raw_desc)
            invk = _INVOKE_PROPERTYGET if attr_name in _PARAM_PROPERTY_NAMES else _INVOKE_FUNC
            specs.append(
                MemberSpec(
                    name=attr_name,
                    memid=memid,
                    invkinds=(invk,),
                    required_params=req,
                    optional_params=opt,
                    return_vt=_VT_VARIANT,
                    param_names=pnames,
                )
            )
            continue

        # Plain class attribute (e.g., Application.Version / Application.Name)
        specs.append(
            MemberSpec(
                name=attr_name,
                memid=memid,
                invkinds=(_INVOKE_PROPERTYGET,),
                required_params=0,
                optional_params=0,
                return_vt=_ret_vt_for_annotation(type(raw_desc)),
                param_names=(),
            )
        )

    # 4. Append all WorksheetFunction spreadsheet callables cleanly so early/PowerShell discovery works.
    if target_cls.__name__ == "WorksheetFunction":
        from hms_excel.spec_loader import SpecLoader

        spec = SpecLoader.default()
        seen_wf: set[str] = set(used_names)
        for wf in sorted(spec.worksheet_functions, key=lambda x: x.com_name.lower()):
            cname = wf.com_name
            low = cname.lower()
            if not cname or low in seen_wf or not cname.isidentifier():
                continue
            seen_wf.add(low)
            req = max(0, min(8, int(wf.min_args)))
            max_a = max(req, min(8, int(wf.max_args)))
            opt = max(0, max_a - req)
            pnames = tuple(f"Arg{i + 1}" for i in range(req + opt))
            specs.append(
                MemberSpec(
                    name=cname,
                    memid=next_dispid,
                    invkinds=(_INVOKE_FUNC,),
                    required_params=req,
                    optional_params=opt,
                    return_vt=_VT_VARIANT,
                    param_names=pnames,
                )
            )
            next_dispid += 1

    return specs


def interface_dispid_map(target_cls: type[Any]) -> tuple[dict[str, int], dict[int, str]]:
    """Return ``(lower_name_to_dispid, dispid_to_attr_name)`` matching compiled ``.tlb``."""
    name_to_dispid: dict[str, int] = {}
    dispid_to_name: dict[int, str] = {}
    for member in build_interface_members(target_cls):
        if member.memid == _DISPID_VALUE:
            name_to_dispid.setdefault("_value_", _DISPID_VALUE)
            name_to_dispid.setdefault(member.name.lower(), _DISPID_VALUE)
            dispid_to_name[_DISPID_VALUE] = "_value_"
        elif member.memid == _DISPID_NEWENUM:
            name_to_dispid["_newenum"] = _DISPID_NEWENUM
            dispid_to_name[_DISPID_NEWENUM] = "_NewEnum"
        else:
            name_to_dispid[member.name.lower()] = member.memid
            dispid_to_name[member.memid] = member.name
    return name_to_dispid, dispid_to_name


def _com_call(ptr: int | ctypes.c_void_p, slot: int, restype: Any, *pairs: tuple[Any, Any]) -> Any:
    raw = ptr.value if isinstance(ptr, ctypes.c_void_p) else int(ptr)
    vtbl_p = ctypes.cast(raw, ctypes.POINTER(ctypes.c_void_p))[0]
    vtbl = ctypes.cast(vtbl_p, ctypes.POINTER(ctypes.c_void_p))
    fn = ctypes.WINFUNCTYPE(restype, ctypes.c_void_p, *(t for t, _ in pairs))(vtbl[slot])
    return fn(raw, *(v for _, v in pairs))


def _check_hr(hr: int, op: str) -> None:
    if hr < 0:
        raise OSError(f"{op} failed with HRESULT=0x{hr & 0xFFFFFFFF:08X}")


def _release_com_ptrs(ptrs: list[ctypes.c_void_p]) -> None:
    for ptr in reversed(ptrs):
        if ptr.value:
            try:
                _com_call(ptr, 2, wt.ULONG)
            except Exception:  # noqa: BLE001
                pass
            ptr.value = None


def build_typelib_file(
    output_path: str | Path,
    *,
    classes: tuple[type[Any], ...] | None = None,
    coclass_clsid: str = "{B7C8D210-9F4A-4C7B-8E21-52B19F10A001}",
) -> Path:
    """Compile and save the WIN64 COM TypeLib (``.tlb``) to ``output_path``."""
    if sys.platform != "win32":
        raise RuntimeError("TypeLib generation is only supported on Windows")

    if classes is None:
        from .com_server import WRAPPABLE_TYPES

        classes = WRAPPABLE_TYPES

    out = Path(output_path).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp_out = out.with_name(f"{out.stem}.tmp.{uuid.uuid4().hex[:6]}{out.suffix}")
    stdole_path = Path(os.environ.get("SystemRoot") or r"C:\Windows") / "System32" / "stdole2.tlb"

    oleaut = ctypes.OleDLL("oleaut32")
    create_tlb2 = oleaut.CreateTypeLib2
    create_tlb2.argtypes = [ctypes.c_int, wt.LPCWSTR, ctypes.POINTER(ctypes.c_void_p)]
    create_tlb2.restype = ctypes.c_long

    load_tlb = oleaut.LoadTypeLib
    load_tlb.argtypes = [wt.LPCWSTR, ctypes.POINTER(ctypes.c_void_p)]
    load_tlb.restype = ctypes.c_long

    iid_idispatch = _to_guid("{00020400-0000-0000-C000-000000000046}")
    iid_itypeinfo = _to_guid("{00020401-0000-0000-C000-000000000046}")

    cleanup_ptrs: list[ctypes.c_void_p] = []
    app_iface_ptr: ctypes.c_void_p | None = None

    try:
        stdole = ctypes.c_void_p()
        _check_hr(int(load_tlb(str(stdole_path), ctypes.byref(stdole))), "LoadTypeLib(stdole2.tlb)")
        cleanup_ptrs.append(stdole)

        ti_disp = ctypes.c_void_p()
        _check_hr(
            int(
                _com_call(
                    stdole,
                    6,
                    ctypes.c_long,
                    (ctypes.POINTER(_GUID), ctypes.byref(iid_idispatch)),
                    (ctypes.POINTER(ctypes.c_void_p), ctypes.byref(ti_disp)),
                )
            ),
            "stdole.GetTypeInfoOfGuid(IDispatch)",
        )
        cleanup_ptrs.append(ti_disp)

        ctlib = ctypes.c_void_p()
        _check_hr(int(create_tlb2(_SYS_WIN64, str(tmp_out), ctypes.byref(ctlib))), "CreateTypeLib2")
        cleanup_ptrs.append(ctlib)

        lib_guid = _to_guid(TYPELIB_GUID)
        _check_hr(int(_com_call(ctlib, 4, ctypes.c_long, (wt.LPCWSTR, TYPELIB_NAME))), "SetName")
        _check_hr(
            int(_com_call(ctlib, 5, ctypes.c_long, (ctypes.c_uint16, TYPELIB_VERSION[0]), (ctypes.c_uint16, TYPELIB_VERSION[1]))),
            "SetVersion",
        )
        _check_hr(int(_com_call(ctlib, 6, ctypes.c_long, (ctypes.POINTER(_GUID), ctypes.byref(lib_guid)))), "SetGuid")
        _check_hr(int(_com_call(ctlib, 7, ctypes.c_long, (wt.LPCWSTR, TYPELIB_DOC))), "SetDocString")
        _check_hr(int(_com_call(ctlib, 10, ctypes.c_long, (ctypes.c_uint32, 0))), "SetLcid")

        from hms_excel.spec_loader import SpecLoader

        kept_enum_buffers: list[Any] = []
        spec_enums = SpecLoader.default().enums
        seen_ifaces: set[str] = set()

        for enum_name, members in spec_enums.items():
            if enum_name.lower() in seen_ifaces:
                continue
            seen_ifaces.add(enum_name.lower())

            eti = ctypes.c_void_p()
            _check_hr(
                int(
                    _com_call(
                        ctlib,
                        3,
                        ctypes.c_long,
                        (wt.LPCWSTR, enum_name),
                        (ctypes.c_int, _TKIND_ENUM),
                        (ctypes.POINTER(ctypes.c_void_p), ctypes.byref(eti)),
                    )
                ),
                f"CreateTypeInfo({enum_name})",
            )
            cleanup_ptrs.append(eti)

            eguid = _to_guid(enum_guid(enum_name))
            _check_hr(
                int(_com_call(eti, 3, ctypes.c_long, (ctypes.POINTER(_GUID), ctypes.byref(eguid)))),
                f"SetGuid({enum_name})",
            )

            for v_idx, (m_name, m_val) in enumerate(members.items()):
                v_buf = _VARIANT()
                v_buf.vt = _VT_I4
                v_buf.u.lVal = int(ctypes.c_int32(int(m_val)).value)

                vd = _VARDESC()
                vd.memid = 0x40000000 + v_idx
                vd.lpstrSchema = None
                vd.u.lpvarValue = ctypes.pointer(v_buf)
                vd.elemdescVar.tdesc.vt = _VT_I4
                vd.elemdescVar.paramdesc.wParamFlags = 0
                vd.wVarFlags = 0
                vd.varkind = _VAR_CONST
                kept_enum_buffers.append((v_buf, vd))

                _check_hr(
                    int(
                        _com_call(
                            eti,
                            14,
                            ctypes.c_long,
                            (ctypes.c_uint, v_idx),
                            (ctypes.POINTER(_VARDESC), ctypes.byref(vd)),
                        )
                    ),
                    f"AddVarDesc({enum_name}.{m_name})",
                )
                _check_hr(
                    int(
                        _com_call(
                            eti,
                            16,
                            ctypes.c_long,
                            (ctypes.c_uint, v_idx),
                            (wt.LPCWSTR, str(m_name)),
                        )
                    ),
                    f"SetVarName({enum_name}.{m_name})",
                )

            _check_hr(int(_com_call(eti, 25, ctypes.c_long)), f"LayOut({enum_name})")

        for cls in classes:
            iface_name = interface_name_for_type(cls)
            if iface_name.lower() in seen_ifaces:
                continue
            seen_ifaces.add(iface_name.lower())

            cti = ctypes.c_void_p()
            _check_hr(
                int(
                    _com_call(
                        ctlib,
                        3,
                        ctypes.c_long,
                        (wt.LPCWSTR, iface_name),
                        (ctypes.c_int, _TKIND_DISPATCH),
                        (ctypes.POINTER(ctypes.c_void_p), ctypes.byref(cti)),
                    )
                ),
                f"CreateTypeInfo({iface_name})",
            )
            cleanup_ptrs.append(cti)

            if_guid = _to_guid(interface_guid(iface_name))
            _check_hr(int(_com_call(cti, 3, ctypes.c_long, (ctypes.POINTER(_GUID), ctypes.byref(if_guid)))), "SetGuid")
            _check_hr(int(_com_call(cti, 4, ctypes.c_long, (ctypes.c_uint, _TYPEFLAG_FDISPATCHABLE))), "SetTypeFlags")

            href = ctypes.c_uint32()
            _check_hr(
                int(
                    _com_call(
                        cti,
                        8,
                        ctypes.c_long,
                        (ctypes.c_void_p, ti_disp.value),
                        (ctypes.POINTER(ctypes.c_uint32), ctypes.byref(href)),
                    )
                ),
                f"AddRefTypeInfo({iface_name})",
            )
            _check_hr(
                int(_com_call(cti, 10, ctypes.c_long, (ctypes.c_uint, 0), (ctypes.c_uint32, href.value))),
                f"AddImplType({iface_name})",
            )

            func_idx = 0
            for spec in build_interface_members(cls):
                for invk in spec.invkinds:
                    fd = _FUNCDESC()
                    fd.memid = int(spec.memid)
                    fd.funckind = _FUNC_DISPATCH
                    fd.invkind = int(invk)
                    fd.callconv = _CC_STDCALL

                    if invk == _INVOKE_PROPERTYPUT:
                        total_params = int(spec.required_params) + int(spec.optional_params) + 1
                        opt_count = int(spec.optional_params)
                        ret_vt = _VT_VOID
                    else:
                        total_params = int(spec.required_params) + int(spec.optional_params)
                        opt_count = int(spec.optional_params)
                        ret_vt = int(spec.return_vt)

                    fd.cParams = total_params
                    fd.cParamsOpt = opt_count
                    fd.elemdescFunc.tdesc.vt = ret_vt

                    params_arr = None
                    if total_params > 0:
                        params_arr = (_ELEMDESC * total_params)()
                        req_limit = int(spec.required_params)
                        for p_idx in range(total_params):
                            params_arr[p_idx].tdesc.vt = _VT_VARIANT
                            is_rhs = invk == _INVOKE_PROPERTYPUT and p_idx == total_params - 1
                            is_opt = (not is_rhs) and (p_idx >= req_limit)
                            params_arr[p_idx].paramdesc.wParamFlags = (
                                (_PARAMFLAG_FIN | _PARAMFLAG_FOPT) if is_opt else _PARAMFLAG_FIN
                            )
                        fd.lprgelemdescParam = ctypes.cast(params_arr, ctypes.POINTER(_ELEMDESC))

                    _check_hr(
                        int(
                            _com_call(
                                cti,
                                9,
                                ctypes.c_long,
                                (ctypes.c_uint, func_idx),
                                (ctypes.POINTER(_FUNCDESC), ctypes.byref(fd)),
                            )
                        ),
                        f"AddFuncDesc({iface_name}.{spec.name})",
                    )

                    # SetFuncAndParamNames rule in OAIdl: PROPERTYPUT names omit the RHS value arg.
                    if invk == _INVOKE_PROPERTYPUT:
                        index_pnames = spec.param_names[: max(0, total_params - 1)]
                        names_list = [spec.name, *index_pnames]
                    else:
                        names_list = [spec.name, *spec.param_names[:total_params]]
                        while len(names_list) < 1 + total_params:
                            names_list.append(f"p{len(names_list)}")

                    names_arr = (wt.LPCWSTR * len(names_list))(*names_list)
                    _check_hr(
                        int(
                            _com_call(
                                cti,
                                15,
                                ctypes.c_long,
                                (ctypes.c_uint, func_idx),
                                (ctypes.POINTER(wt.LPCWSTR), names_arr),
                                (ctypes.c_uint, len(names_list)),
                            )
                        ),
                        f"SetFuncAndParamNames({iface_name}.{spec.name})",
                    )
                    func_idx += 1

            _check_hr(int(_com_call(cti, 25, ctypes.c_long)), f"LayOut({iface_name})")
            if iface_name == "_Application":
                app_iface_ptr = cti

        if app_iface_ptr is not None:
            ti_app = ctypes.c_void_p()
            _check_hr(
                int(
                    _com_call(
                        app_iface_ptr,
                        0,
                        ctypes.c_long,
                        (ctypes.POINTER(_GUID), ctypes.byref(iid_itypeinfo)),
                        (ctypes.POINTER(ctypes.c_void_p), ctypes.byref(ti_app)),
                    )
                ),
                "QueryInterface(_Application, ITypeInfo)",
            )
            cleanup_ptrs.append(ti_app)

            co = ctypes.c_void_p()
            _check_hr(
                int(
                    _com_call(
                        ctlib,
                        3,
                        ctypes.c_long,
                        (wt.LPCWSTR, "Application"),
                        (ctypes.c_int, _TKIND_COCLASS),
                        (ctypes.POINTER(ctypes.c_void_p), ctypes.byref(co)),
                    )
                ),
                "CreateTypeInfo(coclass Application)",
            )
            cleanup_ptrs.append(co)

            co_guid = _to_guid(coclass_clsid)
            _check_hr(int(_com_call(co, 3, ctypes.c_long, (ctypes.POINTER(_GUID), ctypes.byref(co_guid)))), "SetGuid(coclass)")
            _check_hr(int(_com_call(co, 4, ctypes.c_long, (ctypes.c_uint, _TYPEFLAG_FCANCREATE))), "SetTypeFlags(coclass)")
            href_co = ctypes.c_uint32()
            _check_hr(
                int(
                    _com_call(
                        co,
                        8,
                        ctypes.c_long,
                        (ctypes.c_void_p, ti_app.value),
                        (ctypes.POINTER(ctypes.c_uint32), ctypes.byref(href_co)),
                    )
                ),
                "AddRefTypeInfo(coclass Application)",
            )
            _check_hr(
                int(_com_call(co, 10, ctypes.c_long, (ctypes.c_uint, 0), (ctypes.c_uint32, href_co.value))),
                "AddImplType(coclass Application)",
            )
            _check_hr(
                int(_com_call(co, 11, ctypes.c_long, (ctypes.c_uint, 0), (ctypes.c_int, _IMPLTYPEFLAG_FDEFAULT))),
                "SetImplTypeFlags(coclass Application)",
            )
            _check_hr(int(_com_call(co, 25, ctypes.c_long)), "LayOut(coclass Application)")

        _check_hr(int(_com_call(ctlib, 12, ctypes.c_long)), "SaveAllChanges")
        _release_com_ptrs(cleanup_ptrs)
        cleanup_ptrs.clear()
        os.replace(tmp_out, out)
        return out
    finally:
        if cleanup_ptrs:
            _release_com_ptrs(cleanup_ptrs)
        if tmp_out.exists():
            try:
                tmp_out.unlink()
            except OSError:
                pass
