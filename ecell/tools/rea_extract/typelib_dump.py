"""Windows oleaut32 COM ITypeLib/ITypeInfo extractor for EXCEL.EXE."""

from __future__ import annotations

import ctypes
import ctypes.wintypes as wt
import json
from pathlib import Path
from typing import Any

_REGKIND_NONE = 2

_TYPEKIND_NAMES: dict[int, str] = {
    0: "enum",
    1: "record",
    2: "module",
    3: "interface",
    4: "dispatch",
    5: "coclass",
    6: "alias",
    7: "union",
}

_INVKIND_NAMES: dict[int, str] = {
    1: "func",
    2: "propget",
    4: "propput",
    8: "propputref",
}

_VT_NAMES: dict[int, str] = {
    0: "EMPTY",
    1: "NULL",
    2: "I2",
    3: "I4",
    4: "R4",
    5: "R8",
    6: "CY",
    7: "DATE",
    8: "BSTR",
    9: "IDispatch",
    10: "ERROR",
    11: "BOOL",
    12: "VARIANT",
    13: "IUnknown",
    14: "DECIMAL",
    16: "I1",
    17: "UI1",
    18: "UI2",
    19: "UI4",
    20: "I8",
    21: "UI8",
    22: "INT",
    23: "UINT",
    24: "VOID",
    25: "HRESULT",
    26: "PTR",
    27: "SAFEARRAY",
    28: "CARRAY",
    29: "USERDEFINED",
    30: "LPSTR",
    31: "LPWSTR",
}

_CORE_DETAIL_INTERFACES = frozenset(
    {
        "_Application",
        "Application",
        "_Workbook",
        "Workbook",
        "_Worksheet",
        "Worksheet",
        "Range",
        "WorksheetFunction",
        "Window",
        "Font",
        "Interior",
        "Border",
        "Borders",
        "Names",
        "Name",
        "Style",
        "Chart",
        "PivotTable",
    }
)

_COM_BOILERPLATE_METHODS = frozenset(
    {
        "QueryInterface",
        "AddRef",
        "Release",
        "GetTypeInfoCount",
        "GetTypeInfo",
        "GetIDsOfNames",
        "Invoke",
        "Application",
        "Creator",
        "Parent",
    }
)

# Built-in Excel worksheet functions omitted from WorksheetFunction COM interface
# because they share names with VBA keywords or VBA runtime functions.
_VBA_SHADOWED_WORKSHEET_FUNCTIONS: list[dict[str, Any]] = [
    {"name": "ABS", "params": ["Number"], "min_args": 1, "max_args": 1, "return_type": "R8", "category": "Math & Trig"},
    {"name": "CELL", "params": ["Info_type", "Reference"], "min_args": 1, "max_args": 2, "return_type": "VARIANT", "category": "Information"},
    {"name": "CHAR", "params": ["Number"], "min_args": 1, "max_args": 1, "return_type": "BSTR", "category": "Text"},
    {"name": "CODE", "params": ["Text"], "min_args": 1, "max_args": 1, "return_type": "I4", "category": "Text"},
    {"name": "DATE", "params": ["Year", "Month", "Day"], "min_args": 3, "max_args": 3, "return_type": "R8", "category": "Date & Time"},
    {"name": "DAY", "params": ["Serial_number"], "min_args": 1, "max_args": 1, "return_type": "I4", "category": "Date & Time"},
    {"name": "ERROR.TYPE", "params": ["Error_val"], "min_args": 1, "max_args": 1, "return_type": "I4", "category": "Information"},
    {"name": "EXACT", "params": ["Text1", "Text2"], "min_args": 2, "max_args": 2, "return_type": "BOOL", "category": "Text"},
    {"name": "EXP", "params": ["Number"], "min_args": 1, "max_args": 1, "return_type": "R8", "category": "Math & Trig"},
    {"name": "FALSE", "params": [], "min_args": 0, "max_args": 0, "return_type": "BOOL", "category": "Logical"},
    {"name": "HOUR", "params": ["Serial_number"], "min_args": 1, "max_args": 1, "return_type": "I4", "category": "Date & Time"},
    {"name": "IF", "params": ["Logical_test", "Value_if_true", "Value_if_false"], "min_args": 2, "max_args": 3, "return_type": "VARIANT", "category": "Logical"},
    {"name": "IFS", "params": ["Logical_test1", "Value_if_true1"], "min_args": 2, "max_args": 254, "return_type": "VARIANT", "category": "Logical"},
    {"name": "INFO", "params": ["Type_text"], "min_args": 1, "max_args": 1, "return_type": "VARIANT", "category": "Information"},
    {"name": "INT", "params": ["Number"], "min_args": 1, "max_args": 1, "return_type": "I4", "category": "Math & Trig"},
    {"name": "LEFT", "params": ["Text", "Num_chars"], "min_args": 1, "max_args": 2, "return_type": "BSTR", "category": "Text"},
    {"name": "LEFTB", "params": ["Text", "Num_bytes"], "min_args": 1, "max_args": 2, "return_type": "BSTR", "category": "Text"},
    {"name": "LEN", "params": ["Text"], "min_args": 1, "max_args": 1, "return_type": "I4", "category": "Text"},
    {"name": "LENB", "params": ["Text"], "min_args": 1, "max_args": 1, "return_type": "I4", "category": "Text"},
    {"name": "LOWER", "params": ["Text"], "min_args": 1, "max_args": 1, "return_type": "BSTR", "category": "Text"},
    {"name": "MID", "params": ["Text", "Start_num", "Num_chars"], "min_args": 3, "max_args": 3, "return_type": "BSTR", "category": "Text"},
    {"name": "MIDB", "params": ["Text", "Start_num", "Num_bytes"], "min_args": 3, "max_args": 3, "return_type": "BSTR", "category": "Text"},
    {"name": "MINUTE", "params": ["Serial_number"], "min_args": 1, "max_args": 1, "return_type": "I4", "category": "Date & Time"},
    {"name": "MOD", "params": ["Number", "Divisor"], "min_args": 2, "max_args": 2, "return_type": "R8", "category": "Math & Trig"},
    {"name": "MONTH", "params": ["Serial_number"], "min_args": 1, "max_args": 1, "return_type": "I4", "category": "Date & Time"},
    {"name": "N", "params": ["Value"], "min_args": 1, "max_args": 1, "return_type": "R8", "category": "Information"},
    {"name": "NA", "params": [], "min_args": 0, "max_args": 0, "return_type": "ERROR", "category": "Information"},
    {"name": "NOT", "params": ["Logical"], "min_args": 1, "max_args": 1, "return_type": "BOOL", "category": "Logical"},
    {"name": "NOW", "params": [], "min_args": 0, "max_args": 0, "return_type": "R8", "category": "Date & Time"},
    {"name": "RIGHT", "params": ["Text", "Num_chars"], "min_args": 1, "max_args": 2, "return_type": "BSTR", "category": "Text"},
    {"name": "RIGHTB", "params": ["Text", "Num_bytes"], "min_args": 1, "max_args": 2, "return_type": "BSTR", "category": "Text"},
    {"name": "SECOND", "params": ["Serial_number"], "min_args": 1, "max_args": 1, "return_type": "I4", "category": "Date & Time"},
    {"name": "SIGN", "params": ["Number"], "min_args": 1, "max_args": 1, "return_type": "I4", "category": "Math & Trig"},
    {"name": "SWITCH", "params": ["Expression", "Value1", "Result1"], "min_args": 3, "max_args": 254, "return_type": "VARIANT", "category": "Logical"},
    {"name": "T", "params": ["Value"], "min_args": 1, "max_args": 1, "return_type": "BSTR", "category": "Text"},
    {"name": "TIME", "params": ["Hour", "Minute", "Second"], "min_args": 3, "max_args": 3, "return_type": "R8", "category": "Date & Time"},
    {"name": "TODAY", "params": [], "min_args": 0, "max_args": 0, "return_type": "R8", "category": "Date & Time"},
    {"name": "TRUE", "params": [], "min_args": 0, "max_args": 0, "return_type": "BOOL", "category": "Logical"},
    {"name": "TYPE", "params": ["Value"], "min_args": 1, "max_args": 1, "return_type": "I4", "category": "Information"},
    {"name": "UPPER", "params": ["Text"], "min_args": 1, "max_args": 1, "return_type": "BSTR", "category": "Text"},
    {"name": "VALUE", "params": ["Text"], "min_args": 1, "max_args": 1, "return_type": "R8", "category": "Text"},
    {"name": "YEAR", "params": ["Serial_number"], "min_args": 1, "max_args": 1, "return_type": "I4", "category": "Date & Time"},
]

_FUNCTION_CATEGORY_GROUPS: dict[str, tuple[str, ...]] = {
    "Financial": (
        "ACCRINT", "ACCRINTM", "AMORDEGRC", "AMORLINC", "COUPDAYBS", "COUPDAYS",
        "COUPDAYSNC", "COUPNCD", "COUPNUM", "COUPPCD", "CUMIPMT", "CUMPRINC",
        "DB", "DDB", "DISC", "DOLLARDE", "DOLLARFR", "DURATION", "EFFECT", "FV",
        "FVSCHEDULE", "INTRATE", "IPMT", "IRR", "ISPMT", "MDURATION", "MIRR",
        "NOMINAL", "NPER", "NPV", "ODDFPRICE", "ODDFYIELD", "ODDLPRICE",
        "ODDLYIELD", "PDURATION", "PMT", "PPMT", "PRICE", "PRICEDISC",
        "PRICEMAT", "PV", "RATE", "RECEIVED", "RRI", "SLN", "STOCKHISTORY",
        "SYD", "TBILLEQ", "TBILLPRICE", "TBILLYIELD", "VDB", "XIRR", "XNPV",
        "YIELD", "YIELDDISC", "YIELDMAT",
    ),
    "Date & Time": (
        "DATE", "DATEVALUE", "DAY", "DAYS", "DAYS360", "EDATE", "EOMONTH",
        "HOUR", "ISOWEEKNUM", "MINUTE", "MONTH", "NETWORKDAYS",
        "NETWORKDAYS.INTL", "NOW", "SECOND", "TIME", "TIMEVALUE", "TODAY",
        "WEEKDAY", "WEEKNUM", "WORKDAY", "WORKDAY.INTL", "YEAR", "YEARFRAC",
    ),
    "Math & Trig": (
        "ABS", "ACOS", "ACOSH", "ACOT", "ACOTH", "AGGREGATE", "ARABIC", "ASIN",
        "ASINH", "ATAN", "ATAN2", "ATANH", "BASE", "CEILING", "CEILING.MATH",
        "CEILING.PRECISE", "COMBIN", "COMBINA", "COS", "COSH", "COT", "COTH",
        "CSC", "CSCH", "DECIMAL", "DEGREES", "EVEN", "EXP", "FACT",
        "FACTDOUBLE", "FLOOR", "FLOOR.MATH", "FLOOR.PRECISE", "GCD", "INT",
        "ISO.CEILING", "LCM", "LN", "LOG", "LOG10", "MDETERM", "MINVERSE",
        "MMULT", "MOD", "MROUND", "MULTINOMIAL", "MUNIT", "ODD", "PI", "POWER",
        "PRODUCT", "QUOTIENT", "RADIANS", "RAND", "RANDARRAY", "RANDBETWEEN",
        "ROMAN", "ROUND", "ROUNDBAHTDOWN", "ROUNDBAHTUP", "ROUNDDOWN",
        "ROUNDUP", "SEC", "SECH", "SEQUENCE", "SERIESSUM", "SIGN", "SIN",
        "SINH", "SQRT", "SQRTPI", "SUBTOTAL", "SUM", "SUMIF", "SUMIFS",
        "SUMPRODUCT", "SUMSQ", "SUMX2MY2", "SUMX2PY2", "SUMXMY2", "TAN",
        "TANH", "TRUNC",
    ),
    "Statistical": (
        "AVEDEV", "AVERAGE", "AVERAGEA", "AVERAGEIF", "AVERAGEIFS",
        "BETADIST", "BETA.DIST", "BETAINV", "BETA.INV", "BINOMDIST",
        "BINOM.DIST", "BINOM.DIST.RANGE", "BINOM.INV", "CHIDIST", "CHIINV",
        "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT",
        "CHISQ.TEST", "CHITEST", "CONFIDENCE", "CONFIDENCE.NORM",
        "CONFIDENCE.T", "CORREL", "COUNT", "COUNTA", "COUNTBLANK", "COUNTIF",
        "COUNTIFS", "COVAR", "COVARIANCE.P", "COVARIANCE.S", "CRITBINOM",
        "DEVSQ", "EXPONDIST", "EXPON.DIST", "FDIST", "FINV", "F.DIST",
        "F.DIST.RT", "F.INV", "F.INV.RT", "FISHER", "FISHERINV", "FORECAST",
        "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY",
        "FORECAST.ETS.STAT", "FORECAST.LINEAR", "FREQUENCY", "FTEST",
        "F.TEST", "GAMMA", "GAMMADIST", "GAMMA.DIST", "GAMMAINV", "GAMMA.INV",
        "GAMMALN", "GAMMALN.PRECISE", "GAUSS", "GEOMEAN", "GROWTH", "HARMEAN",
        "HYPGEOMDIST", "HYPGEOM.DIST", "INTERCEPT", "KURT", "LARGE", "LINEST",
        "LOGEST", "LOGINV", "LOGNORMDIST", "LOGNORM.DIST", "LOGNORM.INV",
        "MAX", "MAXA", "MAXIFS", "MEDIAN", "MIN", "MINA", "MINIFS", "MODE",
        "MODE.MULT", "MODE.SNGL", "NEGBINOMDIST", "NEGBINOM.DIST", "NORMDIST",
        "NORM.DIST", "NORMINV", "NORM.INV", "NORMSDIST", "NORM.S.DIST",
        "NORMSINV", "NORM.S.INV", "PEARSON", "PERCENTILE", "PERCENTILE.EXC",
        "PERCENTILE.INC", "PERCENTRANK", "PERCENTRANK.EXC", "PERCENTRANK.INC",
        "PERMUT", "PERMUTATIONA", "PHI", "POISSON", "POISSON.DIST", "PROB",
        "QUARTILE", "QUARTILE.EXC", "QUARTILE.INC", "RANK", "RANK.AVG",
        "RANK.EQ", "RSQ", "SKEW", "SKEW.P", "SLOPE", "SMALL", "STANDARDIZE",
        "STDEV", "STDEVA", "STDEVP", "STDEVPA", "STDEV.P", "STDEV.S", "STEYX",
        "TDIST", "T.DIST", "T.DIST.2T", "T.DIST.RT", "TINV", "T.INV",
        "T.INV.2T", "TREND", "TRIMMEAN", "TTEST", "T.TEST", "VAR", "VARA",
        "VARP", "VARPA", "VAR.P", "VAR.S", "WEIBULL", "WEIBULL.DIST", "ZTEST",
        "Z.TEST",
    ),
    "Lookup & Reference": (
        "ADDRESS", "AREAS", "CHOOSE", "COLUMN", "COLUMNS", "FILTER",
        "FORMULATEXT", "GETPIVOTDATA", "HLOOKUP", "HYPERLINK", "INDEX",
        "INDIRECT", "LOOKUP", "MATCH", "OFFSET", "ROW", "ROWS", "RTD", "SORT",
        "SORTBY", "TRANSPOSE", "UNIQUE", "VLOOKUP", "XLOOKUP", "XMATCH",
    ),
    "Database": (
        "DAVERAGE", "DCOUNT", "DCOUNTA", "DGET", "DMAX", "DMIN", "DPRODUCT",
        "DSTDEV", "DSTDEVP", "DSUM", "DVAR", "DVARP",
    ),
    "Text": (
        "ARRAYTOTEXT", "ASC", "BAHTTEXT", "CHAR", "CLEAN", "CODE", "CONCAT",
        "CONCATENATE", "DBCS", "DOLLAR", "EXACT", "FIND", "FINDB", "FIXED",
        "LEFT", "LEFTB", "LEN", "LENB", "LOWER", "MID", "MIDB", "NUMBERVALUE",
        "PHONETIC", "PROPER", "REPLACE", "REPLACEB", "REPT", "RIGHT",
        "RIGHTB", "SEARCH", "SEARCHB", "SUBSTITUTE", "T", "TEXT", "TEXTJOIN",
        "THAIDAYOFWEEK", "THAIDIGIT", "THAIMONTHOFYEAR", "THAINUMSOUND",
        "THAINUMSTRING", "THAISTRINGLENGTH", "THAIYEAR", "TRIM", "UNICHAR",
        "UNICODE", "UPPER", "USDOLLAR", "VALUE", "VALUETOTEXT",
    ),
    "Logical": (
        "AND", "FALSE", "IF", "IFERROR", "IFNA", "IFS", "NOT", "OR", "SINGLE",
        "SWITCH", "TRUE", "XOR",
    ),
    "Information": (
        "CELL", "ERROR.TYPE", "FIELDVALUE", "INFO", "ISBLANK", "ISERR",
        "ISERROR", "ISEVEN", "ISFORMULA", "ISLOGICAL", "ISNA", "ISNONTEXT",
        "ISNUMBER", "ISODD", "ISREF", "ISTEXT", "ISTHAIDIGIT", "N", "NA",
        "SHEET", "SHEETS", "TYPE",
    ),
    "Engineering": (
        "BESSELI", "BESSELJ", "BESSELK", "BESSELY", "BIN2DEC", "BIN2HEX",
        "BIN2OCT", "BITAND", "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR",
        "COMPLEX", "CONVERT", "DEC2BIN", "DEC2HEX", "DEC2OCT", "DELTA", "ERF",
        "ERF.PRECISE", "ERFC", "ERFC.PRECISE", "GESTEP", "HEX2BIN", "HEX2DEC",
        "HEX2OCT", "IMABS", "IMAGINARY", "IMARGUMENT", "IMCONJUGATE", "IMCOS",
        "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMDIV", "IMEXP", "IMLN",
        "IMLOG10", "IMLOG2", "IMPOWER", "IMPRODUCT", "IMREAL", "IMSEC",
        "IMSECH", "IMSIN", "IMSINH", "IMSQRT", "IMSUB", "IMSUM", "IMTAN",
        "OCT2BIN", "OCT2DEC", "OCT2HEX",
    ),
    "Web": ("ENCODEURL", "FILTERXML", "WEBSERVICE"),
}

_FUNCTION_CATEGORIES: dict[str, str] = {
    fn_name: category
    for category, fn_names in _FUNCTION_CATEGORY_GROUPS.items()
    for fn_name in fn_names
}


class _GUID(ctypes.Structure):
    _fields_ = [
        ("Data1", wt.DWORD),
        ("Data2", wt.WORD),
        ("Data3", wt.WORD),
        ("Data4", ctypes.c_ubyte * 8),
    ]

    def __str__(self) -> str:
        d4 = "".join(f"{b:02X}" for b in self.Data4)
        return f"{{{self.Data1:08X}-{self.Data2:04X}-{self.Data3:04X}-{d4[:4]}-{d4[4:]}}}"


class _TYPEDESC(ctypes.Structure):
    pass


class _ARRAYDESC(ctypes.Structure):
    pass


class _TYPEDESC_U(ctypes.Union):
    _fields_ = [
        ("lptdesc", ctypes.POINTER(_TYPEDESC)),
        ("lpadesc", ctypes.POINTER(_ARRAYDESC)),
        ("hreftype", wt.DWORD),
    ]


_TYPEDESC._fields_ = [("u", _TYPEDESC_U), ("vt", wt.WORD)]


class _PARAMDESCEX(ctypes.Structure):
    _fields_ = [("cBytes", wt.ULONG), ("varDefaultValue", ctypes.c_ubyte * 24)]


class _PARAMDESC(ctypes.Structure):
    _fields_ = [("pparamdescex", ctypes.POINTER(_PARAMDESCEX)), ("wParamFlags", wt.USHORT)]


class _IDLDESC(ctypes.Structure):
    _fields_ = [("dwReserved", ctypes.c_size_t), ("wIDLFlags", wt.USHORT)]


class _ELEMDESC_U(ctypes.Union):
    _fields_ = [("idldesc", _IDLDESC), ("paramdesc", _PARAMDESC)]


class _ELEMDESC(ctypes.Structure):
    _fields_ = [("tdesc", _TYPEDESC), ("u", _ELEMDESC_U)]


class _TYPEATTR(ctypes.Structure):
    _fields_ = [
        ("guid", _GUID),
        ("lcid", wt.DWORD),
        ("dwReserved", wt.DWORD),
        ("memidConstructor", wt.LONG),
        ("memidDestructor", wt.LONG),
        ("lpstrSchema", wt.LPWSTR),
        ("cbSizeInstance", wt.ULONG),
        ("typekind", ctypes.c_int),
        ("cFuncs", wt.WORD),
        ("cVars", wt.WORD),
        ("cImplTypes", wt.WORD),
        ("cbSizeVft", wt.WORD),
        ("cbAlignment", wt.WORD),
        ("wTypeFlags", wt.WORD),
        ("wMajorVerNum", wt.WORD),
        ("wMinorVerNum", wt.WORD),
        ("tdescAlias", _TYPEDESC),
        ("idldescType", _IDLDESC),
    ]


class _FUNCDESC(ctypes.Structure):
    _fields_ = [
        ("memid", wt.LONG),
        ("lprgscode", ctypes.POINTER(ctypes.c_long)),
        ("lprgelemdescParam", ctypes.POINTER(_ELEMDESC)),
        ("funckind", ctypes.c_int),
        ("invkind", ctypes.c_int),
        ("callconv", ctypes.c_int),
        ("cParams", wt.SHORT),
        ("cParamsOpt", wt.SHORT),
        ("oVft", wt.SHORT),
        ("cScodes", wt.SHORT),
        ("elemdescFunc", _ELEMDESC),
        ("wFuncFlags", wt.WORD),
    ]


class _VARIANT_MIN(ctypes.Structure):
    _fields_ = [
        ("vt", wt.WORD),
        ("w1", wt.WORD),
        ("w2", wt.WORD),
        ("w3", wt.WORD),
        ("val", ctypes.c_longlong),
        ("pad", ctypes.c_longlong),
    ]


class _VARDESC_U(ctypes.Union):
    _fields_ = [("oInst", wt.ULONG), ("lpvarValue", ctypes.POINTER(_VARIANT_MIN))]


class _VARDESC(ctypes.Structure):
    _fields_ = [
        ("memid", wt.LONG),
        ("lpstrSchema", wt.LPWSTR),
        ("u", _VARDESC_U),
        ("elemdescVar", _ELEMDESC),
        ("wVarFlags", wt.WORD),
        ("varkind", ctypes.c_int),
    ]


_oleaut32 = ctypes.WinDLL("oleaut32")
_oleaut32.LoadTypeLibEx.argtypes = [wt.LPCWSTR, ctypes.c_int, ctypes.POINTER(ctypes.c_void_p)]
_oleaut32.LoadTypeLibEx.restype = ctypes.HRESULT
_oleaut32.SysFreeString.argtypes = [ctypes.c_void_p]
_oleaut32.SysFreeString.restype = None


def _vtable(ptr: ctypes.c_void_p) -> ctypes.POINTER(ctypes.c_void_p):
    return ctypes.cast(ptr, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents


def _release(ptr: ctypes.c_void_p) -> None:
    if ptr and ptr.value:
        vt = _vtable(ptr)
        ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)(vt[2])(ptr)


def _consume_bstr(bptr: ctypes.c_void_p | int | None) -> str:
    addr = bptr.value if isinstance(bptr, ctypes.c_void_p) else bptr
    if not addr:
        return ""
    try:
        return ctypes.wstring_at(addr)
    finally:
        _oleaut32.SysFreeString(addr)


def _resolve_tdesc(ti_ptr: ctypes.c_void_p, ti_vt: Any, tdesc: _TYPEDESC, depth: int = 0) -> str:
    vt = tdesc.vt
    if depth > 4:
        return _VT_NAMES.get(vt, f"VT_{vt}")
    if vt == 26 and tdesc.u.lptdesc:
        inner = _resolve_tdesc(ti_ptr, ti_vt, tdesc.u.lptdesc.contents, depth + 1)
        return f"PTR<{inner}>"
    if vt == 27 and tdesc.u.lptdesc:
        inner = _resolve_tdesc(ti_ptr, ti_vt, tdesc.u.lptdesc.contents, depth + 1)
        return f"SAFEARRAY<{inner}>"
    if vt == 29:
        get_ref = ctypes.WINFUNCTYPE(
            ctypes.HRESULT, ctypes.c_void_p, wt.DWORD, ctypes.POINTER(ctypes.c_void_p)
        )(ti_vt[14])
        ref_ti = ctypes.c_void_p()
        if get_ref(ti_ptr, tdesc.u.hreftype, ctypes.byref(ref_ti)) == 0 and ref_ti.value:
            try:
                ref_vt = _vtable(ref_ti)
                get_doc = ctypes.WINFUNCTYPE(
                    ctypes.HRESULT,
                    ctypes.c_void_p,
                    wt.LONG,
                    ctypes.POINTER(ctypes.c_void_p),
                    ctypes.c_void_p,
                    ctypes.c_void_p,
                    ctypes.c_void_p,
                )(ref_vt[12])
                bname = ctypes.c_void_p()
                if get_doc(ref_ti, -1, ctypes.byref(bname), None, None, None) == 0:
                    name = _consume_bstr(bname)
                    if name:
                        return name
            finally:
                _release(ref_ti)
        return "USERDEFINED"
    return _VT_NAMES.get(vt, f"VT_{vt}")


def _to_excel_formula_name(com_name: str) -> str:
    return com_name.replace("_", ".").upper()


def _infer_category(name: str) -> str:
    up = name.upper()
    if up in _FUNCTION_CATEGORIES:
        return _FUNCTION_CATEGORIES[up]
    if up.startswith("IS"):
        return "Information"
    if up.startswith(("IM", "BIT")):
        return "Engineering"
    return "Worksheet"


def _extract_enum_members(ti_ptr: ctypes.c_void_p, ti_vt: Any, c_vars: int) -> dict[str, int]:
    get_vd = ctypes.WINFUNCTYPE(
        ctypes.HRESULT, ctypes.c_void_p, ctypes.c_uint, ctypes.POINTER(ctypes.POINTER(_VARDESC))
    )(ti_vt[6])
    rel_vd = ctypes.WINFUNCTYPE(None, ctypes.c_void_p, ctypes.POINTER(_VARDESC))(ti_vt[21])
    get_names = ctypes.WINFUNCTYPE(
        ctypes.HRESULT,
        ctypes.c_void_p,
        wt.LONG,
        ctypes.POINTER(ctypes.c_void_p),
        ctypes.c_uint,
        ctypes.POINTER(ctypes.c_uint),
    )(ti_vt[7])
    members: dict[str, int] = {}
    for vi in range(c_vars):
        pvd = ctypes.POINTER(_VARDESC)()
        if get_vd(ti_ptr, vi, ctypes.byref(pvd)) != 0 or not pvd:
            continue
        try:
            vd = pvd.contents
            bnames = (ctypes.c_void_p * 1)()
            pc = ctypes.c_uint()
            if get_names(ti_ptr, vd.memid, bnames, 1, ctypes.byref(pc)) == 0 and pc.value:
                vname = _consume_bstr(bnames[0])
                if vd.varkind == 2 and vd.u.lpvarValue:
                    members[vname] = int(ctypes.c_long(vd.u.lpvarValue.contents.val).value)
        finally:
            rel_vd(ti_ptr, pvd)
    return members


def _extract_methods(ti_ptr: ctypes.c_void_p, ti_vt: Any, c_funcs: int) -> list[dict[str, Any]]:
    get_fd = ctypes.WINFUNCTYPE(
        ctypes.HRESULT, ctypes.c_void_p, ctypes.c_uint, ctypes.POINTER(ctypes.POINTER(_FUNCDESC))
    )(ti_vt[5])
    rel_fd = ctypes.WINFUNCTYPE(None, ctypes.c_void_p, ctypes.POINTER(_FUNCDESC))(ti_vt[20])
    get_names = ctypes.WINFUNCTYPE(
        ctypes.HRESULT,
        ctypes.c_void_p,
        wt.LONG,
        ctypes.POINTER(ctypes.c_void_p),
        ctypes.c_uint,
        ctypes.POINTER(ctypes.c_uint),
    )(ti_vt[7])

    methods: list[dict[str, Any]] = []
    for fi in range(c_funcs):
        pfd = ctypes.POINTER(_FUNCDESC)()
        if get_fd(ti_ptr, fi, ctypes.byref(pfd)) != 0 or not pfd:
            continue
        try:
            fd = pfd.contents
            max_names = max(1, int(fd.cParams) + 1)
            bnames = (ctypes.c_void_p * max_names)()
            pc = ctypes.c_uint()
            if get_names(ti_ptr, fd.memid, bnames, max_names, ctypes.byref(pc)) != 0 or pc.value == 0:
                continue
            parts = [_consume_bstr(bnames[k]) for k in range(pc.value)]
            mname = parts[0]
            param_names = parts[1:]

            params: list[dict[str, Any]] = []
            first_opt = fd.cParams - max(0, fd.cParamsOpt) if fd.cParamsOpt >= 0 else fd.cParams
            for pi in range(fd.cParams):
                pname = param_names[pi] if pi < len(param_names) else f"Arg{pi + 1}"
                ptype = (
                    _resolve_tdesc(ti_ptr, ti_vt, fd.lprgelemdescParam[pi].tdesc)
                    if fd.lprgelemdescParam
                    else "VARIANT"
                )
                params.append(
                    {
                        "name": pname,
                        "type": ptype,
                        "optional": pi >= first_opt or fd.cParamsOpt == -1,
                    }
                )

            methods.append(
                {
                    "name": mname,
                    "memid": int(fd.memid),
                    "invkind": _INVKIND_NAMES.get(fd.invkind, str(fd.invkind)),
                    "c_params": int(fd.cParams),
                    "c_params_opt": int(fd.cParamsOpt),
                    "return_type": _resolve_tdesc(ti_ptr, ti_vt, fd.elemdescFunc.tdesc),
                    "params": params,
                }
            )
        finally:
            rel_fd(ti_ptr, pfd)
    return methods


def _build_worksheet_functions(wf_methods: list[dict[str, Any]]) -> list[dict[str, Any]]:
    by_name: dict[str, dict[str, Any]] = {}
    for m in wf_methods:
        com_name = m["name"]
        if (
            com_name in _COM_BOILERPLATE_METHODS
            or com_name.startswith("_")
            or com_name.startswith("Dummy")
            or m["invkind"] != "func"
        ):
            continue
        excel_name = _to_excel_formula_name(com_name)
        params = m["params"]
        min_args = sum(1 for p in params if not p["optional"])
        max_args = 254 if m["c_params_opt"] == -1 else len(params)
        by_name[excel_name] = {
            "name": excel_name,
            "com_name": com_name,
            "params": [p["name"] for p in params],
            "min_args": min_args,
            "max_args": max_args,
            "return_type": m["return_type"],
            "category": _infer_category(excel_name),
            "source": "typelib_WorksheetFunction",
        }

    for builtin in _VBA_SHADOWED_WORKSHEET_FUNCTIONS:
        if builtin["name"] not in by_name:
            by_name[builtin["name"]] = {
                "name": builtin["name"],
                "com_name": builtin["name"],
                "params": list(builtin["params"]),
                "min_args": builtin["min_args"],
                "max_args": builtin["max_args"],
                "return_type": builtin["return_type"],
                "category": builtin["category"],
                "source": "excel_builtin_vba_shadowed",
            }

    return [by_name[k] for k in sorted(by_name)]


def extract_typelib(exe_path: Path | str, out_path: Path | str) -> dict[str, Any]:
    """Load TypeLib read-only from ``exe_path`` and write ``typelib.json`` & ``worksheet_functions.json``."""
    exe = Path(exe_path)
    if not exe.is_file():
        raise FileNotFoundError(f"Excel binary not found: {exe}")

    target = Path(out_path)
    if target.suffix.lower() == ".json":
        typelib_json_path = target
        wf_json_path = target.parent / "worksheet_functions.json"
    else:
        typelib_json_path = target / "typelib.json"
        wf_json_path = target / "worksheet_functions.json"
    typelib_json_path.parent.mkdir(parents=True, exist_ok=True)

    p_lib = ctypes.c_void_p()
    hr = _oleaut32.LoadTypeLibEx(str(exe), _REGKIND_NONE, ctypes.byref(p_lib))
    if hr != 0 or not p_lib.value:
        raise OSError(f"LoadTypeLibEx failed for {exe} with HRESULT 0x{hr & 0xFFFFFFFF:08x}")

    type_infos: list[dict[str, Any]] = []
    enums: dict[str, dict[str, int]] = {}
    wf_methods: list[dict[str, Any]] = []

    try:
        lib_vt = _vtable(p_lib)
        count = int(ctypes.WINFUNCTYPE(ctypes.c_uint, ctypes.c_void_p)(lib_vt[3])(p_lib))
        get_ti = ctypes.WINFUNCTYPE(
            ctypes.HRESULT, ctypes.c_void_p, ctypes.c_uint, ctypes.POINTER(ctypes.c_void_p)
        )(lib_vt[4])
        get_lib_doc = ctypes.WINFUNCTYPE(
            ctypes.HRESULT,
            ctypes.c_void_p,
            ctypes.c_int,
            ctypes.POINTER(ctypes.c_void_p),
            ctypes.POINTER(ctypes.c_void_p),
            ctypes.POINTER(wt.DWORD),
            ctypes.POINTER(ctypes.c_void_p),
        )(lib_vt[9])

        b_lib_name = ctypes.c_void_p()
        b_lib_doc = ctypes.c_void_p()
        get_lib_doc(p_lib, -1, ctypes.byref(b_lib_name), ctypes.byref(b_lib_doc), None, None)
        lib_name = _consume_bstr(b_lib_name)
        lib_doc = _consume_bstr(b_lib_doc)

        for idx in range(count):
            b_name = ctypes.c_void_p()
            b_doc = ctypes.c_void_p()
            get_lib_doc(p_lib, idx, ctypes.byref(b_name), ctypes.byref(b_doc), None, None)
            name = _consume_bstr(b_name)
            doc = _consume_bstr(b_doc)

            ti = ctypes.c_void_p()
            if get_ti(p_lib, idx, ctypes.byref(ti)) != 0 or not ti.value:
                continue
            try:
                ti_vt = _vtable(ti)
                pta = ctypes.POINTER(_TYPEATTR)()
                get_ta = ctypes.WINFUNCTYPE(
                    ctypes.HRESULT, ctypes.c_void_p, ctypes.POINTER(ctypes.POINTER(_TYPEATTR))
                )(ti_vt[3])
                rel_ta = ctypes.WINFUNCTYPE(
                    None, ctypes.c_void_p, ctypes.POINTER(_TYPEATTR)
                )(ti_vt[19])
                if get_ta(ti, ctypes.byref(pta)) != 0 or not pta:
                    continue
                try:
                    ta = pta.contents
                    kind = _TYPEKIND_NAMES.get(ta.typekind, f"unknown_{ta.typekind}")
                    entry: dict[str, Any] = {
                        "index": idx,
                        "name": name,
                        "doc_string": doc,
                        "kind": kind,
                        "guid": str(ta.guid),
                        "func_count": int(ta.cFuncs),
                        "var_count": int(ta.cVars),
                        "impl_types": int(ta.cImplTypes),
                    }
                    if kind == "enum" and ta.cVars > 0:
                        members = _extract_enum_members(ti, ti_vt, ta.cVars)
                        entry["members"] = members
                        enums[name] = members
                    if name in _CORE_DETAIL_INTERFACES and ta.cFuncs > 0:
                        methods = _extract_methods(ti, ti_vt, ta.cFuncs)
                        entry["methods"] = methods
                        if name == "WorksheetFunction":
                            wf_methods = methods
                    type_infos.append(entry)
                finally:
                    rel_ta(ti, pta)
            finally:
                _release(ti)
    finally:
        _release(p_lib)

    worksheet_functions = _build_worksheet_functions(wf_methods)

    typelib_payload: dict[str, Any] = {
        "source": str(exe),
        "library_name": lib_name,
        "library_doc": lib_doc,
        "type_info_count": len(type_infos),
        "enum_count": len(enums),
        "enums": enums,
        "type_infos": type_infos,
    }
    wf_payload: dict[str, Any] = {
        "source": str(exe),
        "typelib_method_count": len(
            [f for f in worksheet_functions if f["source"] == "typelib_WorksheetFunction"]
        ),
        "function_count": len(worksheet_functions),
        "functions": worksheet_functions,
    }

    typelib_json_path.write_text(
        json.dumps(typelib_payload, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    wf_json_path.write_text(
        json.dumps(wf_payload, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    return typelib_payload
