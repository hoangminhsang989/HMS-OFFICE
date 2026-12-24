"""Read-only Windows ODBC/DSN connector backed by inbox ``odbc32.dll`` via ``ctypes``.

Zero external binary dependencies (0 MB installer footprint); supports optional
``pyodbc`` fallback when requested or when ``odbc32.dll`` is unavailable on
non-Windows platforms.
"""

from __future__ import annotations

import ctypes
from ctypes import wintypes
import importlib
import re
import sys
from typing import Any

# ODBC C handle & status constants (sql.h / sqlext.h)
SQL_HANDLE_ENV = 1
SQL_HANDLE_DBC = 2
SQL_HANDLE_STMT = 3

SQL_NULL_HANDLE = ctypes.c_void_p(0)

SQL_SUCCESS = 0
SQL_SUCCESS_WITH_INFO = 1
SQL_NO_DATA = 100
SQL_ERROR = -1
SQL_INVALID_HANDLE = -2

SQL_ATTR_ODBC_VERSION = 200
SQL_OV_ODBC3 = 3

SQL_ATTR_ACCESS_MODE = 101
SQL_MODE_READ_ONLY = 1
SQL_ATTR_LOGIN_TIMEOUT = 103
SQL_IS_UINTEGER = -5

SQL_DRIVER_NOPROMPT = 0
SQL_NTS = -3
SQL_FETCH_NEXT = 1
SQL_FETCH_FIRST = 2

SQL_C_WCHAR = -8
SQL_NULL_DATA = -1
SQL_NO_TOTAL = -4

# Standard SQL data type codes for light Python type conversion
_SQL_INTEGER_TYPES = frozenset({-6, -5, 4, 5})  # TINYINT, BIGINT, INTEGER, SMALLINT
_SQL_FLOAT_TYPES = frozenset({2, 3, 6, 7, 8})  # NUMERIC, DECIMAL, FLOAT, REAL, DOUBLE
_SQL_BIT_TYPE = -7

SQLRETURN = ctypes.c_short
SQLHANDLE = ctypes.c_void_p
SQLSMALLINT = ctypes.c_short
SQLUSMALLINT = ctypes.c_ushort
SQLINTEGER = ctypes.c_int32
SQLUINTEGER = ctypes.c_uint32
SQLLEN = ctypes.c_ssize_t
SQLULEN = ctypes.c_size_t

_ALLOWED_SQL_START_RE = re.compile(r"^\s*\(*\s*(SELECT|WITH|SHOW|EXPLAIN|DESCRIBE|VALUES)\b", re.IGNORECASE)
_FORBIDDEN_SQL_KEYWORD_RE = re.compile(
    r"\b(INSERT|UPDATE|DELETE|DROP|ALTER|CREATE|REPLACE|TRUNCATE|MERGE|"
    r"INTO|ATTACH|DETACH|EXEC|EXECUTE|CALL|GRANT|REVOKE|VACUUM|REINDEX|"
    r"OPENROWSET|OPENDATASOURCE|XP_CMDSHELL)\b",
    re.IGNORECASE,
)


def strip_sql_comments_and_literals(sql: str) -> str:
    """Replace SQL comments (``--``, ``/*...*/``) and quoted literals (``'...'``, ``"..."``) cleanly."""
    out: list[str] = []
    i = 0
    n = len(sql)
    while i < n:
        ch = sql[i]
        nxt = sql[i + 1] if i + 1 < n else ""
        if ch == "-" and nxt == "-":
            i += 2
            while i < n and sql[i] not in "\r\n":
                i += 1
            out.append(" ")
            continue
        if ch == "/" and nxt == "*":
            i += 2
            while i + 1 < n and not (sql[i] == "*" and sql[i + 1] == "/"):
                i += 1
            i += 2
            out.append(" ")
            continue
        if ch == "'":
            i += 1
            while i < n:
                if sql[i] == "'":
                    if i + 1 < n and sql[i + 1] == "'":
                        i += 2
                        continue
                    i += 1
                    break
                i += 1
            out.append(" '' ")
            continue
        if ch == '"':
            i += 1
            while i < n:
                if sql[i] == '"':
                    if i + 1 < n and sql[i + 1] == '"':
                        i += 2
                        continue
                    i += 1
                    break
                i += 1
            out.append(' "" ')
            continue
        out.append(ch)
        i += 1
    return "".join(out)


def validate_readonly_sql(sql: str) -> str:
    """Validate that an ODBC query is a single read-only SELECT/WITH/SHOW/EXPLAIN statement."""
    cleaned = str(sql or "").strip()
    if not cleaned:
        raise ValueError("ODBC SQL query cannot be empty")
    stripped = strip_sql_comments_and_literals(cleaned).strip()
    while stripped.endswith(";"):
        stripped = stripped[:-1].rstrip()
    if not stripped:
        raise ValueError("ODBC SQL query cannot be empty")
    if ";" in stripped:
        raise ValueError("ODBC connector allows only a single read-only SQL statement")
    if not _ALLOWED_SQL_START_RE.match(stripped):
        raise ValueError(
            "ODBC connector is read-only and only allows SELECT, WITH, SHOW, EXPLAIN, DESCRIBE, or VALUES queries"
        )
    m = _FORBIDDEN_SQL_KEYWORD_RE.search(stripped)
    if m:
        raise ValueError(
            f"Mutating or privileged SQL keyword '{m.group(1).upper()}' is blocked in read-only ODBC queries"
        )
    return cleaned


def _load_odbc32_dll(odbc_dll: Any | None = None) -> Any:
    """Load and bind prototypes on ``odbc32.dll`` (or accept injected mock DLL)."""
    if odbc_dll is not None:
        return odbc_dll
    if sys.platform != "win32":
        raise RuntimeError("Native odbc32.dll connector requires Windows; install pyodbc on this platform")
    dll = ctypes.WinDLL("odbc32")
    _bind_odbc32_prototypes(dll)
    return dll


def _bind_odbc32_prototypes(dll: Any) -> None:
    """Declare explicit 64-bit safe C prototypes on ``ctypes.WinDLL('odbc32')``."""
    if getattr(dll, "_hms_prototypes_bound", False):
        return
    dll.SQLAllocHandle.argtypes = [SQLSMALLINT, SQLHANDLE, ctypes.POINTER(SQLHANDLE)]
    dll.SQLAllocHandle.restype = SQLRETURN

    dll.SQLSetEnvAttr.argtypes = [SQLHANDLE, SQLINTEGER, ctypes.c_void_p, SQLINTEGER]
    dll.SQLSetEnvAttr.restype = SQLRETURN

    dll.SQLSetConnectAttrW.argtypes = [SQLHANDLE, SQLINTEGER, ctypes.c_void_p, SQLINTEGER]
    dll.SQLSetConnectAttrW.restype = SQLRETURN

    dll.SQLDriverConnectW.argtypes = [
        SQLHANDLE,
        wintypes.HWND,
        ctypes.c_wchar_p,
        SQLSMALLINT,
        ctypes.c_wchar_p,
        SQLSMALLINT,
        ctypes.POINTER(SQLSMALLINT),
        SQLUSMALLINT,
    ]
    dll.SQLDriverConnectW.restype = SQLRETURN

    dll.SQLConnectW.argtypes = [
        SQLHANDLE,
        ctypes.c_wchar_p,
        SQLSMALLINT,
        ctypes.c_wchar_p,
        SQLSMALLINT,
        ctypes.c_wchar_p,
        SQLSMALLINT,
    ]
    dll.SQLConnectW.restype = SQLRETURN

    dll.SQLExecDirectW.argtypes = [SQLHANDLE, ctypes.c_wchar_p, SQLINTEGER]
    dll.SQLExecDirectW.restype = SQLRETURN

    dll.SQLNumResultCols.argtypes = [SQLHANDLE, ctypes.POINTER(SQLSMALLINT)]
    dll.SQLNumResultCols.restype = SQLRETURN

    dll.SQLDescribeColW.argtypes = [
        SQLHANDLE,
        SQLUSMALLINT,
        ctypes.c_wchar_p,
        SQLSMALLINT,
        ctypes.POINTER(SQLSMALLINT),
        ctypes.POINTER(SQLSMALLINT),
        ctypes.POINTER(SQLULEN),
        ctypes.POINTER(SQLSMALLINT),
        ctypes.POINTER(SQLSMALLINT),
    ]
    dll.SQLDescribeColW.restype = SQLRETURN

    dll.SQLFetch.argtypes = [SQLHANDLE]
    dll.SQLFetch.restype = SQLRETURN

    dll.SQLGetData.argtypes = [
        SQLHANDLE,
        SQLUSMALLINT,
        SQLSMALLINT,
        ctypes.c_void_p,
        SQLLEN,
        ctypes.POINTER(SQLLEN),
    ]
    dll.SQLGetData.restype = SQLRETURN

    dll.SQLDisconnect.argtypes = [SQLHANDLE]
    dll.SQLDisconnect.restype = SQLRETURN

    dll.SQLFreeHandle.argtypes = [SQLSMALLINT, SQLHANDLE]
    dll.SQLFreeHandle.restype = SQLRETURN

    dll.SQLGetDiagRecW.argtypes = [
        SQLSMALLINT,
        SQLHANDLE,
        SQLSMALLINT,
        ctypes.c_wchar_p,
        ctypes.POINTER(SQLINTEGER),
        ctypes.c_wchar_p,
        SQLSMALLINT,
        ctypes.POINTER(SQLSMALLINT),
    ]
    dll.SQLGetDiagRecW.restype = SQLRETURN

    dll.SQLDriversW.argtypes = [
        SQLHANDLE,
        SQLUSMALLINT,
        ctypes.c_wchar_p,
        SQLSMALLINT,
        ctypes.POINTER(SQLSMALLINT),
        ctypes.c_wchar_p,
        SQLSMALLINT,
        ctypes.POINTER(SQLSMALLINT),
    ]
    dll.SQLDriversW.restype = SQLRETURN

    dll.SQLDataSourcesW.argtypes = [
        SQLHANDLE,
        SQLUSMALLINT,
        ctypes.c_wchar_p,
        SQLSMALLINT,
        ctypes.POINTER(SQLSMALLINT),
        ctypes.c_wchar_p,
        SQLSMALLINT,
        ctypes.POINTER(SQLSMALLINT),
    ]
    dll.SQLDataSourcesW.restype = SQLRETURN

    dll._hms_prototypes_bound = True


def _ok(rc: int) -> bool:
    return int(rc) in (SQL_SUCCESS, SQL_SUCCESS_WITH_INFO)


def _read_odbc_diagnostics(dll: Any, handle_type: int, handle: Any) -> tuple[str, str]:
    """Return ``(first_sqlstate, formatted_message)`` for an ODBC handle."""
    if not handle:
        return "", "ODBC call failed (null handle)"
    state_buf = ctypes.create_unicode_buffer(16)
    msg_buf = ctypes.create_unicode_buffer(1024)
    native_err = SQLINTEGER(0)
    msg_len = SQLSMALLINT(0)
    records: list[str] = []
    first_state = ""
    rec_no = 1
    while rec_no <= 8:
        rc = dll.SQLGetDiagRecW(
            SQLSMALLINT(handle_type),
            handle,
            SQLSMALLINT(rec_no),
            state_buf,
            ctypes.byref(native_err),
            msg_buf,
            SQLSMALLINT(1024),
            ctypes.byref(msg_len),
        )
        if not _ok(rc):
            break
        state = state_buf.value.strip()
        if not first_state and state:
            first_state = state
        msg = msg_buf.value.strip()
        records.append(f"[{state}] ({native_err.value}) {msg}" if state else msg)
        rec_no += 1
    return first_state, "; ".join(records) if records else "Unknown ODBC error"


def _check_odbc(dll: Any, rc: int, handle_type: int, handle: Any, context: str) -> None:
    if not _ok(rc):
        _state, diag = _read_odbc_diagnostics(dll, handle_type, handle)
        raise RuntimeError(f"ODBC {context} failed (rc={rc}): {diag}")


def _allocate_odbc_env(dll: Any) -> ctypes.c_void_p:
    h_env = SQLHANDLE()
    rc = dll.SQLAllocHandle(SQLSMALLINT(SQL_HANDLE_ENV), SQL_NULL_HANDLE, ctypes.byref(h_env))
    if not _ok(rc) or not h_env.value:
        raise RuntimeError(f"ODBC SQLAllocHandle(ENV) failed (rc={rc})")
    rc = dll.SQLSetEnvAttr(
        h_env,
        SQLINTEGER(SQL_ATTR_ODBC_VERSION),
        ctypes.c_void_p(SQL_OV_ODBC3),
        SQLINTEGER(0),
    )
    if not _ok(rc):
        try:
            _check_odbc(dll, rc, SQL_HANDLE_ENV, h_env, "SQLSetEnvAttr(ODBC3)")
        finally:
            dll.SQLFreeHandle(SQLSMALLINT(SQL_HANDLE_ENV), h_env)
    return h_env


def list_odbc_drivers(*, odbc_dll: Any | None = None) -> list[str]:
    """Enumerate installed ODBC driver names on the local host."""
    dll = _load_odbc32_dll(odbc_dll)
    h_env = _allocate_odbc_env(dll)
    drivers: list[str] = []
    try:
        direction = SQL_FETCH_FIRST
        desc_buf = ctypes.create_unicode_buffer(512)
        attr_buf = ctypes.create_unicode_buffer(1024)
        desc_len = SQLSMALLINT(0)
        attr_len = SQLSMALLINT(0)
        while True:
            rc = dll.SQLDriversW(
                h_env,
                SQLUSMALLINT(direction),
                desc_buf,
                SQLSMALLINT(512),
                ctypes.byref(desc_len),
                attr_buf,
                SQLSMALLINT(1024),
                ctypes.byref(attr_len),
            )
            if int(rc) == SQL_NO_DATA or not _ok(rc):
                break
            name = desc_buf.value.strip()
            if name and name not in drivers:
                drivers.append(name)
            direction = SQL_FETCH_NEXT
    finally:
        dll.SQLFreeHandle(SQLSMALLINT(SQL_HANDLE_ENV), h_env)
    return drivers


def list_odbc_dsns(*, odbc_dll: Any | None = None) -> list[dict[str, str]]:
    """Enumerate configured Windows ODBC DSNs (``name`` and ``driver``)."""
    dll = _load_odbc32_dll(odbc_dll)
    h_env = _allocate_odbc_env(dll)
    dsns: list[dict[str, str]] = []
    try:
        direction = SQL_FETCH_FIRST
        name_buf = ctypes.create_unicode_buffer(256)
        desc_buf = ctypes.create_unicode_buffer(512)
        name_len = SQLSMALLINT(0)
        desc_len = SQLSMALLINT(0)
        while True:
            rc = dll.SQLDataSourcesW(
                h_env,
                SQLUSMALLINT(direction),
                name_buf,
                SQLSMALLINT(256),
                ctypes.byref(name_len),
                desc_buf,
                SQLSMALLINT(512),
                ctypes.byref(desc_len),
            )
            if int(rc) == SQL_NO_DATA or not _ok(rc):
                break
            name = name_buf.value.strip()
            if name:
                dsns.append({"name": name, "driver": desc_buf.value.strip()})
            direction = SQL_FETCH_NEXT
    finally:
        dll.SQLFreeHandle(SQLSMALLINT(SQL_HANDLE_ENV), h_env)
    return dsns


def _coerce_odbc_cell(text: str, sql_type: int, decimal_digits: int) -> Any:
    raw = text.rstrip("\x00")
    if sql_type == _SQL_BIT_TYPE:
        low = raw.strip().lower()
        if low in ("1", "true", "t", "y", "yes"):
            return True
        if low in ("0", "false", "f", "n", "no"):
            return False
    if sql_type in _SQL_INTEGER_TYPES:
        try:
            return int(raw.strip())
        except ValueError:
            return raw
    if sql_type in _SQL_FLOAT_TYPES:
        stripped = raw.strip()
        if decimal_digits == 0 and re.fullmatch(r"[+-]?\d+", stripped):
            try:
                return int(stripped)
            except ValueError:
                pass
        try:
            return float(stripped)
        except ValueError:
            return raw
    return raw


def _format_odbc_attr_value(value: str) -> str:
    """Escape a UID/PWD value safely for ODBC connection strings using ``{...}`` bracing."""
    if any(ch in value for ch in ";={} \t"):
        return "{" + value.replace("}", "}}") + "}"
    return value


def _read_odbc_wchar_cell(
    dll: Any,
    h_stmt: Any,
    col_1based: int,
    sql_type: int,
    decimal_digits: int,
) -> Any:
    """Read a column via ``SQLGetData(..., SQL_C_WCHAR)`` handling multi-chunk truncation."""
    chunk_chars = 1024
    buf = ctypes.create_unicode_buffer(chunk_chars)
    buf_bytes = chunk_chars * ctypes.sizeof(ctypes.c_wchar)
    ind = SQLLEN(0)
    parts: list[str] = []
    max_chunks = 4096

    for chunk_no in range(max_chunks):
        rc = dll.SQLGetData(
            h_stmt,
            SQLUSMALLINT(col_1based),
            SQLSMALLINT(SQL_C_WCHAR),
            ctypes.cast(buf, ctypes.c_void_p),
            SQLLEN(buf_bytes),
            ctypes.byref(ind),
        )
        if not _ok(rc):
            if int(rc) == SQL_NO_DATA:
                break
            _check_odbc(dll, rc, SQL_HANDLE_STMT, h_stmt, f"SQLGetData(col={col_1based})")
        if ind.value == SQL_NULL_DATA and not parts:
            return None
        parts.append(buf.value)
        if int(rc) == SQL_SUCCESS:
            break
        state, _diag = _read_odbc_diagnostics(dll, SQL_HANDLE_STMT, h_stmt)
        if state != "01004" and ind.value != SQL_NO_TOTAL and ind.value < buf_bytes:
            break
        if chunk_no == max_chunks - 1:
            raise ValueError(
                f"ODBC column {col_1based} text value exceeded max size ({max_chunks * (chunk_chars - 1)} chars)"
            )

    return _coerce_odbc_cell("".join(parts), sql_type, decimal_digits)


def _fetch_via_odbc32(
    connection_string: str,
    sql: str,
    *,
    dsn: str | None = None,
    username: str | None = None,
    password: str | None = None,
    max_rows: int = 100_000,
    login_timeout: int = 10,
    odbc_dll: Any | None = None,
) -> tuple[list[str], list[list[Any]]]:
    dll = _load_odbc32_dll(odbc_dll)
    h_env = _allocate_odbc_env(dll)
    h_dbc = SQLHANDLE()
    h_stmt = SQLHANDLE()
    connected = False
    try:
        rc = dll.SQLAllocHandle(SQLSMALLINT(SQL_HANDLE_DBC), h_env, ctypes.byref(h_dbc))
        _check_odbc(dll, rc, SQL_HANDLE_ENV, h_env, "SQLAllocHandle(DBC)")

        # Best-effort read-only connection attributes before opening connection
        dll.SQLSetConnectAttrW(
            h_dbc,
            SQLINTEGER(SQL_ATTR_ACCESS_MODE),
            ctypes.c_void_p(SQL_MODE_READ_ONLY),
            SQLINTEGER(SQL_IS_UINTEGER),
        )
        if login_timeout > 0:
            dll.SQLSetConnectAttrW(
                h_dbc,
                SQLINTEGER(SQL_ATTR_LOGIN_TIMEOUT),
                ctypes.c_void_p(int(login_timeout)),
                SQLINTEGER(SQL_IS_UINTEGER),
            )

        conn_str = str(connection_string or "").strip()
        bare_dsn = dsn
        if bare_dsn is None and conn_str:
            m_bare = re.fullmatch(r"DSN\s*=\s*\{?([^;{}]+)\}?\s*;?", conn_str, re.IGNORECASE)
            if m_bare:
                bare_dsn = m_bare.group(1).strip()
                conn_str = ""

        if not conn_str and bare_dsn:
            # Bare DSN connect passes explicit UID/PWD via SQLConnectW
            user_arg = username if username is not None else ""
            pwd_arg = password if password is not None else ""
            rc = dll.SQLConnectW(
                h_dbc,
                str(bare_dsn),
                SQLSMALLINT(SQL_NTS),
                user_arg,
                SQLSMALLINT(SQL_NTS if username is not None else 0),
                pwd_arg,
                SQLSMALLINT(SQL_NTS if password is not None else 0),
            )
            _check_odbc(dll, rc, SQL_HANDLE_DBC, h_dbc, "SQLConnectW")
        else:
            if bare_dsn and not re.search(r"(?:^|;)\s*dsn\s*=", conn_str, re.IGNORECASE):
                conn_str = f"DSN={_format_odbc_attr_value(str(bare_dsn))};" + conn_str
            if username is not None and not re.search(r"(?:^|;)\s*uid\s*=", conn_str, re.IGNORECASE):
                if conn_str and not conn_str.endswith(";"):
                    conn_str += ";"
                conn_str += f"UID={_format_odbc_attr_value(str(username))};"
            if password is not None and not re.search(r"(?:^|;)\s*pwd\s*=", conn_str, re.IGNORECASE):
                if conn_str and not conn_str.endswith(";"):
                    conn_str += ";"
                conn_str += f"PWD={_format_odbc_attr_value(str(password))};"
            out_buf = ctypes.create_unicode_buffer(1024)
            out_len = SQLSMALLINT(0)
            rc = dll.SQLDriverConnectW(
                h_dbc,
                wintypes.HWND(0),
                conn_str,
                SQLSMALLINT(SQL_NTS),
                out_buf,
                SQLSMALLINT(1024),
                ctypes.byref(out_len),
                SQLUSMALLINT(SQL_DRIVER_NOPROMPT),
            )
            _check_odbc(dll, rc, SQL_HANDLE_DBC, h_dbc, "SQLDriverConnectW")
        connected = True

        rc = dll.SQLAllocHandle(SQLSMALLINT(SQL_HANDLE_STMT), h_dbc, ctypes.byref(h_stmt))
        _check_odbc(dll, rc, SQL_HANDLE_DBC, h_dbc, "SQLAllocHandle(STMT)")

        rc = dll.SQLExecDirectW(h_stmt, sql, SQLINTEGER(SQL_NTS))
        _check_odbc(dll, rc, SQL_HANDLE_STMT, h_stmt, "SQLExecDirectW")

        num_cols = SQLSMALLINT(0)
        rc = dll.SQLNumResultCols(h_stmt, ctypes.byref(num_cols))
        _check_odbc(dll, rc, SQL_HANDLE_STMT, h_stmt, "SQLNumResultCols")
        col_count = int(num_cols.value)
        if col_count <= 0:
            return [], []

        col_names: list[str] = []
        col_types: list[tuple[int, int]] = []
        col_name_buf = ctypes.create_unicode_buffer(256)
        name_len = SQLSMALLINT(0)
        data_type = SQLSMALLINT(0)
        col_size = SQLULEN(0)
        dec_digits = SQLSMALLINT(0)
        nullable = SQLSMALLINT(0)

        for idx in range(1, col_count + 1):
            rc = dll.SQLDescribeColW(
                h_stmt,
                SQLUSMALLINT(idx),
                col_name_buf,
                SQLSMALLINT(256),
                ctypes.byref(name_len),
                ctypes.byref(data_type),
                ctypes.byref(col_size),
                ctypes.byref(dec_digits),
                ctypes.byref(nullable),
            )
            _check_odbc(dll, rc, SQL_HANDLE_STMT, h_stmt, f"SQLDescribeColW(col={idx})")
            cname = col_name_buf.value.strip() or f"Column{idx}"
            col_names.append(cname)
            col_types.append((int(data_type.value), int(dec_digits.value)))

        rows: list[list[Any]] = []
        limit = max(1, int(max_rows))
        while len(rows) < limit:
            rc = dll.SQLFetch(h_stmt)
            if int(rc) == SQL_NO_DATA:
                break
            _check_odbc(dll, rc, SQL_HANDLE_STMT, h_stmt, "SQLFetch")
            row = [
                _read_odbc_wchar_cell(dll, h_stmt, idx, sql_t, dec_d)
                for idx, (sql_t, dec_d) in enumerate(col_types, 1)
            ]
            rows.append(row)

        return col_names, rows
    finally:
        if h_stmt.value:
            dll.SQLFreeHandle(SQLSMALLINT(SQL_HANDLE_STMT), h_stmt)
        if connected and h_dbc.value:
            dll.SQLDisconnect(h_dbc)
        if h_dbc.value:
            dll.SQLFreeHandle(SQLSMALLINT(SQL_HANDLE_DBC), h_dbc)
        if h_env.value:
            dll.SQLFreeHandle(SQLSMALLINT(SQL_HANDLE_ENV), h_env)


def _fetch_via_pyodbc(
    connection_string: str,
    sql: str,
    *,
    dsn: str | None = None,
    username: str | None = None,
    password: str | None = None,
    max_rows: int = 100_000,
    login_timeout: int = 10,
    pyodbc_mod: Any | None = None,
) -> tuple[list[str], list[list[Any]]]:
    mod = pyodbc_mod if pyodbc_mod is not None else importlib.import_module("pyodbc")
    conn_str = str(connection_string or "").strip()
    if not conn_str and dsn:
        conn_str = f"DSN={dsn};"
    elif dsn and "dsn=" not in conn_str.lower():
        conn_str = f"DSN={dsn};" + conn_str
    kwargs: dict[str, Any] = {"readonly": True, "timeout": int(login_timeout)}
    if username is not None:
        kwargs["uid"] = username
    if password is not None:
        kwargs["pwd"] = password
    conn = mod.connect(conn_str, **kwargs)
    try:
        cur = conn.cursor()
        try:
            cur.execute(sql)
            desc = cur.description or []
            headers = [str(col[0] or f"Column{i}") for i, col in enumerate(desc, 1)]
            fetched = cur.fetchmany(max(1, int(max_rows)))
            rows = [list(r) for r in fetched]
            return headers, rows
        finally:
            cur.close()
    finally:
        conn.close()


def query_odbc(
    connection_string: str,
    sql: str,
    *,
    dsn: str | None = None,
    username: str | None = None,
    password: str | None = None,
    max_rows: int = 100_000,
    login_timeout: int = 10,
    backend: str = "auto",
    odbc_dll: Any | None = None,
    pyodbc_mod: Any | None = None,
) -> tuple[list[str], list[list[Any]]]:
    """Execute a read-only SQL query over ODBC/DSN and return ``(raw_headers, rows)``."""
    safe_sql = validate_readonly_sql(sql)
    if not str(connection_string or "").strip() and not str(dsn or "").strip():
        raise ValueError("ODBC query requires either a connection string or a DSN name")

    mode = str(backend or "auto").strip().lower()
    if mode not in ("auto", "odbc32", "pyodbc"):
        raise ValueError(f"Unsupported ODBC backend '{backend}'; expected auto, odbc32, or pyodbc")

    if mode == "pyodbc" or pyodbc_mod is not None:
        return _fetch_via_pyodbc(
            connection_string,
            safe_sql,
            dsn=dsn,
            username=username,
            password=password,
            max_rows=max_rows,
            login_timeout=login_timeout,
            pyodbc_mod=pyodbc_mod,
        )

    if mode == "odbc32" or odbc_dll is not None or sys.platform == "win32":
        return _fetch_via_odbc32(
            connection_string,
            safe_sql,
            dsn=dsn,
            username=username,
            password=password,
            max_rows=max_rows,
            login_timeout=login_timeout,
            odbc_dll=odbc_dll,
        )

    return _fetch_via_pyodbc(
        connection_string,
        safe_sql,
        dsn=dsn,
        username=username,
        password=password,
        max_rows=max_rows,
        login_timeout=login_timeout,
    )


__all__ = [
    "strip_sql_comments_and_literals",
    "validate_readonly_sql",
    "list_odbc_drivers",
    "list_odbc_dsns",
    "query_odbc",
]
