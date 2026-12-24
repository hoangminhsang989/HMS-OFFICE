pub mod bridge32;
pub mod host;
pub mod xloper;

pub use host::{
    inspect_pe_machine, parse_xll_type_text, Excel12, Excel12v, Excel4, Excel4v, LPenHelper,
    MdCallBack, MdCallBack12, XLCallVer, XllAddinInfo, XllFunctionSpec, XllHost, XllParamType,
    XllSignature,
};
pub use xloper::{
    xloper12_to_eval_value, xloper4_to_eval_value, XlArray, XlArray12, XlFlow, XlFp, XlFp12,
    XlMRef, XlMRef12, XlOper, XlOper12, XlRef, XlRef12, XlRefList, XlSRef, XlSRef12,
    XLBIT_DLL_FREE, XLBIT_XL_FREE, XLERR_DIV0, XLERR_GETTING_DATA, XLERR_NA, XLERR_NAME,
    XLERR_NULL, XLERR_NUM, XLERR_REF, XLERR_VALUE, XLF_CALLER, XLF_REGISTER, XLF_UNREGISTER,
    XLRET_ABORT, XLRET_FAILED, XLRET_INV_COUNT, XLRET_INV_XLFN, XLRET_INV_XLOPER,
    XLRET_NOT_THREAD_SAFE, XLRET_STACK_OVFL, XLRET_SUCCESS, XLRET_UNCALCED, XLTYPE_BIGDATA,
    XLTYPE_BOOL, XLTYPE_ERR, XLTYPE_FLOW, XLTYPE_INT, XLTYPE_MISSING, XLTYPE_MULTI, XLTYPE_NIL,
    XLTYPE_NUM, XLTYPE_REF, XLTYPE_SREF, XLTYPE_STR, XL_ABORT, XL_COERCE, XL_FREE, XL_GET_HWND,
    XL_GET_INST, XL_GET_NAME, XL_SET, XL_SHEET_ID, XL_SHEET_NM, XL_STACK,
};
