"""Extract Office 2021 TypeLib summaries and NUB tokens into data/office_specs/."""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

ECELL_ROOT = Path(__file__).resolve().parents[1] / "ecell"
OFFICE16_DIR = Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16")
OUT_DIR = Path(__file__).resolve().parents[1] / "data" / "office_specs"

sys.path.insert(0, str(ECELL_ROOT))

from tools.rea_extract.typelib_dump import (  # noqa: E402
    _consume_bstr,
    _extract_enum_members,
    _extract_methods,
    _oleaut32,
    _release,
    _TYPEATTR,
    _TYPEKIND_NAMES,
    _vtable,
)
import ctypes  # noqa: E402
import ctypes.wintypes as wt  # noqa: E402

TARGETS: list[tuple[str, Path, set[str]]] = [
    ("werd", OFFICE16_DIR / "MSWORD.OLB", {"_Application", "Application", "_Document", "Document", "Range", "Selection", "Paragraph", "Paragraphs", "Table", "Tables", "Styles", "Style", "Font", "ParagraphFormat", "PageSetup", "Section", "Sections", "HeaderFooter", "Comments", "Revisions", "MailMerge", "Shapes", "InlineShapes", "Find", "Replacement"}),
    ("ppoint", OFFICE16_DIR / "MSPPT.OLB", {"_Application", "Application", "_Presentation", "Presentation", "Slides", "Slide", "Shapes", "Shape", "TextFrame", "TextRange", "Table", "Master", "Design", "CustomLayout", "SlideShowSettings", "SlideShowTransition", "TimeLine", "Effect", "ColorFormat", "FillFormat", "LineFormat"}),
    ("outlok", OFFICE16_DIR / "MSOUTL.OLB", {"_Application", "Application", "NameSpace", "MAPIFolder", "Folder", "Folders", "Items", "_MailItem", "MailItem", "_AppointmentItem", "AppointmentItem", "_ContactItem", "ContactItem", "_TaskItem", "TaskItem", "Attachments", "Recipients", "Rules", "Rule", "Accounts", "Account"}),
    ("axess", OFFICE16_DIR / "MSACC.OLB", {"_Application", "Application", "DoCmd", "Form", "Forms", "Report", "Reports", "Control", "Controls", "Screen", "CurrentData", "CurrentProject", "AccessObject", "DataAccessPages", "References"}),
    ("publi", OFFICE16_DIR / "MSPUB.TLB", {"_Application", "Application", "_Document", "Document", "Pages", "Page", "Shapes", "Shape", "TextFrame", "TextRange", "Table", "MailMerge", "MasterPages", "PageSetup", "PrintOptions"}),
]


def dump_typelib(app_key: str, src: Path, core_names: set[str]) -> dict[str, Any]:
    if not src.is_file():
        return {"app": app_key, "source": str(src), "error": "missing"}
    p_lib = ctypes.c_void_p()
    hr = _oleaut32.LoadTypeLibEx(str(src), 2, ctypes.byref(p_lib))
    if hr != 0 or not p_lib.value:
        return {"app": app_key, "source": str(src), "error": f"HRESULT 0x{hr & 0xFFFFFFFF:08x}"}

    type_infos: list[dict[str, Any]] = []
    enums: dict[str, dict[str, int]] = {}
    interfaces: dict[str, Any] = {}
    lib_name = ""
    lib_doc = ""
    try:
        lib_vt = _vtable(p_lib)
        count = int(ctypes.WINFUNCTYPE(ctypes.c_uint, ctypes.c_void_p)(lib_vt[3])(p_lib))
        get_ti = ctypes.WINFUNCTYPE(ctypes.HRESULT, ctypes.c_void_p, ctypes.c_uint, ctypes.POINTER(ctypes.c_void_p))(lib_vt[4])
        get_lib_doc = ctypes.WINFUNCTYPE(
            ctypes.HRESULT, ctypes.c_void_p, ctypes.c_int,
            ctypes.POINTER(ctypes.c_void_p), ctypes.POINTER(ctypes.c_void_p),
            ctypes.POINTER(wt.DWORD), ctypes.POINTER(ctypes.c_void_p),
        )(lib_vt[9])
        b_name = ctypes.c_void_p()
        b_doc = ctypes.c_void_p()
        get_lib_doc(p_lib, -1, ctypes.byref(b_name), ctypes.byref(b_doc), None, None)
        lib_name = _consume_bstr(b_name)
        lib_doc = _consume_bstr(b_doc)

        for idx in range(count):
            bn = ctypes.c_void_p()
            bd = ctypes.c_void_p()
            get_lib_doc(p_lib, idx, ctypes.byref(bn), ctypes.byref(bd), None, None)
            name = _consume_bstr(bn)
            doc = _consume_bstr(bd)
            ti = ctypes.c_void_p()
            if get_ti(p_lib, idx, ctypes.byref(ti)) != 0 or not ti.value:
                continue
            try:
                ti_vt = _vtable(ti)
                pta = ctypes.POINTER(_TYPEATTR)()
                get_ta = ctypes.WINFUNCTYPE(ctypes.HRESULT, ctypes.c_void_p, ctypes.POINTER(ctypes.POINTER(_TYPEATTR)))(ti_vt[3])
                rel_ta = ctypes.WINFUNCTYPE(None, ctypes.c_void_p, ctypes.POINTER(_TYPEATTR))(ti_vt[19])
                if get_ta(ti, ctypes.byref(pta)) != 0 or not pta:
                    continue
                try:
                    ta = pta.contents
                    kind = _TYPEKIND_NAMES.get(ta.typekind, f"unknown_{ta.typekind}")
                    entry = {
                        "index": idx,
                        "name": name,
                        "doc": doc,
                        "kind": kind,
                        "guid": str(ta.guid),
                        "func_count": int(ta.cFuncs),
                        "var_count": int(ta.cVars),
                    }
                    if kind == "enum" and ta.cVars > 0:
                        enums[name] = _extract_enum_members(ti, ti_vt, ta.cVars)
                    if name in core_names and ta.cFuncs > 0:
                        interfaces[name] = _extract_methods(ti, ti_vt, ta.cFuncs)
                    type_infos.append(entry)
                finally:
                    rel_ta(ti, pta)
            finally:
                _release(ti)
    finally:
        _release(p_lib)

    payload = {
        "app": app_key,
        "source": str(src),
        "library_name": lib_name,
        "library_doc": lib_doc,
        "type_info_count": len(type_infos),
        "enum_count": len(enums),
        "interface_count": len(interfaces),
        "enums": enums,
        "interfaces": interfaces,
    }
    return payload


def main() -> int:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    summary: list[dict[str, Any]] = []
    for app_key, src, core in TARGETS:
        payload = dump_typelib(app_key, src, core)
        out_path = OUT_DIR / f"{app_key}_typelib.json"
        out_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
        summary.append({
            "app": app_key,
            "type_infos": payload.get("type_info_count", 0),
            "enums": payload.get("enum_count", 0),
            "core_interfaces": list((payload.get("interfaces") or {}).keys()),
            "error": payload.get("error"),
        })
    print(json.dumps(summary, indent=2, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
