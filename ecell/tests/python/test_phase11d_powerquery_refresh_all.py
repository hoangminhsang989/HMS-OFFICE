"""Phase 11D tests: Power Query Enterprise Connectors & Dependency Refresh Pipeline."""

from __future__ import annotations

import ctypes
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import os
from pathlib import Path
import subprocess
import sys
import threading
import types

from PySide6.QtCore import Qt, qInstallMessageHandler
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication
import pytest

from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge
from hms_excel.data_tools.odbc_connector import (
    list_odbc_drivers,
    list_odbc_dsns,
    query_odbc,
    validate_readonly_sql,
)
from hms_excel.data_tools.power_query import (
    PowerQueryDefinition,
    QueryStep,
    combine_folder,
    evaluate_query,
    from_excel_workbook,
    from_odbc,
    from_rest_api,
    load_queries_from_workbook,
    load_query_to_sheet,
    parse_m_script,
    render_m_script,
)
from hms_excel.ui.dialogs.power_query_dialog import PowerQueryDialog, QueriesConnectionsDialog


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    yield app


@pytest.fixture()
def qt_warnings():
    captured: list[str] = []

    def handler(msg_type, _ctx, msg):  # noqa: ANN001, ANN202
        name = getattr(msg_type, "name", str(msg_type))
        if "Warning" in name or "Critical" in name or "Fatal" in name:
            if "QFontDatabase: Cannot find font directory" in msg:
                return
            if QApplication.platformName() == "offscreen" and (
                "This plugin does not support" in msg
                or "Point size <= 0 (-0.750000)" in msg
            ):
                return
            if (
                "OleSetClipboard:" in msg
                or "Retrying to obtain clipboard." in msg
                or "Unable to obtain clipboard." in msg
            ):
                return
            captured.append(f"{name}: {msg}")

    prev = qInstallMessageHandler(handler)
    try:
        yield captured
    finally:
        qInstallMessageHandler(prev)


def _seed_external_workbook(path: Path, *, rows: list[list[str]] | None = None) -> None:
    b = WorkbookBridge()
    b.rename_sheet("Sheet1", "Orders")
    data = rows or [
        ["OrderId", "ProdId", "Qty", "Price"],
        ["101", "P1", "2", "=10*5"],
        ["102", "P2", "3", "40"],
    ]
    b.set_range_inputs(
        [(r, c, val) for r, row in enumerate(data) for c, val in enumerate(row)],
        sheet="Orders",
    )
    b.create_table(0, 0, len(data) - 1, 3, name="OrdersTbl", has_headers=True, sheet="Orders")
    b.update_table("OrdersTbl", show_totals=True, sheet="Orders")
    b.set_table_column_total("OrdersTbl", "Qty", "sum", sheet="Orders")

    b.add_sheet("Config")
    b.set_range_inputs(
        [
            (0, 0, "Code"),
            (0, 1, "Discount"),
            (1, 0, "VIP"),
            (1, 1, "0.15"),
            (2, 0, "STD"),
            (2, 1, "0.05"),
        ],
        sheet="Config",
    )
    b.set_defined_name("DiscountRates", "=Config!$A$1:$B$3")
    b.set_defined_name("DynOrders", "=OFFSET(Orders!$A$1, 0, 0, 3, 2)")
    b.recalculate()
    b.save_file(path)


def test_from_excel_workbook_formats_tables_and_named_ranges(tmp_path: Path):
    for ext in (".xlsx", ".xlsm", ".xlsb", ".xls", ".xltx", ".xltm", ".ods"):
        wb_path = tmp_path / f"src{ext}"
        _seed_external_workbook(wb_path)

        # Read worksheet directly (includes all rows on Config)
        cfg = from_excel_workbook(wb_path, sheet="Config")
        assert cfg.columns == ["Code", "Discount"]
        assert cfg.rows[0] == ["VIP", 0.15]

        # Read explicit A1 subrange on Orders
        sub_rng = from_excel_workbook(wb_path, sheet="Orders", range_ref="B1:C3")
        assert sub_rng.columns == ["ProdId", "Qty"]
        assert sub_rng.rows == [["P1", 2], ["P2", 3]]

        # Read formula evaluation + Table excluding Totals row (OOXML/macro formats preserve ListObjects cleanly)
        if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
            tbl = from_excel_workbook(wb_path, table="OrdersTbl")
            assert tbl.columns == ["OrderId", "ProdId", "Qty", "Price"]
            assert len(tbl.rows) == 2
            assert tbl.rows[0] == [101, "P1", 2, 50]

            nr_static = from_excel_workbook(wb_path, named_range="DiscountRates")
            assert nr_static.columns == ["Code", "Discount"]
            assert nr_static.rows == [["VIP", 0.15], ["STD", 0.05]]

            nr_dyn = from_excel_workbook(wb_path, named_range="DynOrders")
            assert nr_dyn.columns == ["OrderId", "ProdId"]
            assert nr_dyn.rows == [[101, "P1"], [102, "P2"]]

    # M script roundtrip for excel_workbook
    q = PowerQueryDefinition(
        name="ExtOrders",
        source_kind="excel_workbook",
        source_params={"path": str(tmp_path / "src.xlsx"), "table": "OrdersTbl"},
        steps=[QueryStep("FilterRows", {"column": "ProdId", "op": "eq", "value": "P1"}, name="OnlyP1")],
    )
    m = render_m_script(q)
    assert "Excel.Workbook(File.Contents(" in m
    parsed = parse_m_script("ExtOrders", m)
    assert parsed.source_kind == "excel_workbook"
    assert parsed.source_params.get("table") == "OrdersTbl"
    out = evaluate_query(parsed)
    assert len(out.rows) == 1
    assert out.rows[0][0] == 101


def test_combine_folder_multi_format_schema_alignment(tmp_path: Path):
    folder = tmp_path / "monthly"
    folder.mkdir()
    (folder / "01_jan.csv").write_text("OrderId,Amount,Region\n1,100,North\n", encoding="utf-8")

    b_xlsx = WorkbookBridge()
    b_xlsx.set_range_inputs(
        [(0, 0, "OrderId"), (0, 1, "Amount"), (0, 2, "Discount"), (1, 0, "2"), (1, 1, "200"), (1, 2, "10")],
        sheet="Sheet1",
    )
    b_xlsx.save_xlsx(folder / "02_feb.xlsx")

    b_ods = WorkbookBridge()
    b_ods.set_range_inputs(
        [(0, 0, "OrderId"), (0, 1, "Notes"), (0, 2, "Amount"), (1, 0, "3"), (1, 1, "Rush"), (1, 2, "350")],
        sheet="Sheet1",
    )
    b_ods.save_ods(folder / "03_mar.ods")

    # Lock files and unrelated markdown docs should be cleanly ignored
    (folder / "~$02_feb.xlsx").write_bytes(b"lock")
    (folder / "README.md").write_text("ignore me", encoding="utf-8")

    combined = combine_folder(folder)
    assert combined.columns == ["Source.Name", "OrderId", "Amount", "Region", "Discount", "Notes"]
    assert combined.rows == [
        ["01_jan.csv", 1, 100, "North", None, None],
        ["02_feb.xlsx", 2, 200, None, 10, None],
        ["03_mar.ods", 3, 350, None, None, "Rush"],
    ]

    no_src = combine_folder(folder, include_source_name=False)
    assert no_src.columns == ["OrderId", "Amount", "Region", "Discount", "Notes"]
    assert len(no_src.rows) == 3

    # M roundtrip for combine_folder
    q = PowerQueryDefinition(
        name="MonthlyAll",
        source_kind="combine_folder",
        source_params={"dir_path": str(folder), "glob_pattern": "*"},
    )
    m = render_m_script(q)
    assert "Folder.Combine(" in m
    reparsed = parse_m_script("MonthlyAll", m)
    assert reparsed.source_kind == "combine_folder"
    assert len(evaluate_query(reparsed).rows) == 3


def test_from_rest_api_auth_pagination_and_ssrf_guards():
    seen_auth: list[str | None] = []
    seen_custom: list[str | None] = []
    seen_api_keys: list[str | None] = []

    class _Handler(BaseHTTPRequestHandler):
        def log_message(self, fmt, *args):  # noqa: ANN001, ANN202
            return

        def do_GET(self):  # noqa: N802
            if self.path.startswith("/oauth-next"):
                seen_auth.append(self.headers.get("Authorization"))
                seen_custom.append(self.headers.get("X-Client"))
                if self.headers.get("Authorization") != "Bearer tok-xyz":
                    self.send_response(401)
                    self.end_headers()
                    return
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.end_headers()
                if "cursor=p2" in self.path:
                    body = {"value": [{"id": 2, "name": "Beta", "extra": "ok"}]}
                else:
                    body = {
                        "value": [{"id": 1, "name": "Alpha"}],
                        "@odata.nextLink": "/oauth-next?cursor=p2",
                    }
                self.wfile.write(json.dumps(body).encode("utf-8"))
                return

            if self.path.startswith("/paged"):
                seen_api_keys.append(self.headers.get("X-API-Key"))
                if self.headers.get("X-API-Key") != "secret-k":
                    self.send_response(403)
                    self.end_headers()
                    return
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.end_headers()
                if "page=1" in self.path:
                    payload = {"data": {"items": [{"sku": "A", "qty": 5}, {"sku": "B", "qty": 7}]}}
                elif "page=2" in self.path:
                    payload = {"data": {"items": [{"sku": "C", "qty": 9}]}}
                else:
                    payload = {"data": {"items": []}}
                self.wfile.write(json.dumps(payload).encode("utf-8"))
                return

            if self.path.startswith("/cursor-items"):
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.end_headers()
                if "cur=c2" in self.path:
                    payload = {"items": [{"k": 20}], "meta": {"next_cursor": None}}
                else:
                    payload = {"items": [{"k": 10}], "meta": {"next_cursor": "c2"}}
                self.wfile.write(json.dumps(payload).encode("utf-8"))
                return

            if self.path == "/redir-metadata":
                self.send_response(302)
                self.send_header("Location", "http://169.254.169.254/latest/meta-data/")
                self.end_headers()
                return

            self.send_response(404)
            self.end_headers()

    srv = ThreadingHTTPServer(("127.0.0.1", 0), _Handler)
    port = srv.server_address[1]
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    try:
        base = f"http://127.0.0.1:{port}"

        # Default SSRF defense blocks loopback, LAN, IPv4-mapped/decimal metadata IPs
        for bad_url in (
            f"{base}/oauth-next",
            "http://192.168.1.50/api",
            "http://169.254.169.254/latest/meta-data/",
            "http://[::ffff:169.254.169.254]/latest/meta-data/",
            "http://2852039166/latest/meta-data/",
        ):
            with pytest.raises(ValueError, match="Blocked"):
                from_rest_api(bad_url)

        # Metadata remains blocked even under allow_private_network=True or broad IPv6/IPv4 CIDRs
        with pytest.raises(ValueError, match="Blocked"):
            from_rest_api("http://[::ffff:169.254.169.254]/latest/meta-data/", allow_private_network=True)
        with pytest.raises(ValueError, match="Blocked"):
            from_rest_api("http://2852039166/latest/meta-data/", allow_private_network=True)
        with pytest.raises(ValueError, match="Blocked"):
            from_rest_api(
                "http://[::ffff:169.254.169.254]/latest/meta-data/",
                lan_allowlist=["::ffff:169.254.0.0/112"],
            )

        # Cross-origin credential stripping for BOTH custom Authorization/Cookie headers and query API keys
        leaked_headers: list[dict[str, str | None]] = []
        leaked_paths: list[str] = []

        class _CrossOriginHandler(BaseHTTPRequestHandler):
            def log_message(self, fmt, *args):  # noqa: ANN001, ANN202
                return

            def do_GET(self):  # noqa: N802
                leaked_paths.append(self.path)
                leaked_headers.append(
                    {
                        "auth": self.headers.get("Authorization"),
                        "cookie": self.headers.get("Cookie"),
                        "xapi": self.headers.get("X-API-Key"),
                    }
                )
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.end_headers()
                self.wfile.write(json.dumps({"value": [{"id": 99}]}).encode("utf-8"))

        srv_b = ThreadingHTTPServer(("127.0.0.1", 0), _CrossOriginHandler)
        port_b = srv_b.server_address[1]
        tb = threading.Thread(target=srv_b.serve_forever, daemon=True)
        tb.start()
        try:
            cross_url = f"http://127.0.0.1:{port_b}/steal?p=2"

            class _CrossOriginNextHandler(BaseHTTPRequestHandler):
                def log_message(self, fmt, *args):  # noqa: ANN001, ANN202
                    return

                def do_GET(self):  # noqa: N802
                    self.send_response(200)
                    self.send_header("Content-Type", "application/json")
                    self.end_headers()
                    body = {"value": [{"id": 1}], "@odata.nextLink": cross_url}
                    self.wfile.write(json.dumps(body).encode("utf-8"))

            srv_a = ThreadingHTTPServer(("127.0.0.1", 0), _CrossOriginNextHandler)
            port_a = srv_a.server_address[1]
            ta = threading.Thread(target=srv_a.serve_forever, daemon=True)
            ta.start()
            try:
                res_co = from_rest_api(
                    f"http://127.0.0.1:{port_a}/start",
                    headers={"Authorization": "Custom topsecret", "Cookie": "sid=abc"},
                    auth_type="api_key",
                    auth_token="SECRET_KEY",
                    api_key_in="query",
                    pagination_mode="next_link",
                    lan_allowlist=["127.0.0.1"],
                )
                assert [r[0] for r in res_co.rows] == [1, 99]
                assert leaked_paths == ["/steal?p=2"]
                assert leaked_headers == [{"auth": None, "cookie": None, "xapi": None}]
            finally:
                srv_a.shutdown()
                srv_a.server_close()
        finally:
            srv_b.shutdown()
            srv_b.server_close()

        # Explicit LAN allowlist allows localhost server while STILL blocking redirect to 169.254.169.254
        with pytest.raises(ValueError, match="Blocked"):
            from_rest_api(f"{base}/redir-metadata", lan_allowlist=["127.0.0.1"])

        # Bearer + custom header + nextLink relative URL pagination + column union
        res1 = from_rest_api(
            f"{base}/oauth-next",
            headers={"X-Client": "hms-test"},
            auth_type="bearer",
            auth_token="tok-xyz",
            pagination_mode="next_link",
            lan_allowlist=["127.0.0.1"],
        )
        assert res1.columns == ["id", "name", "extra"]
        assert res1.rows == [[1, "Alpha", None], [2, "Beta", "ok"]]
        assert seen_auth == ["Bearer tok-xyz", "Bearer tok-xyz"]
        assert seen_custom == ["hms-test", "hms-test"]

        # API Key header + page pagination stopping cleanly on < page_size
        res2 = from_rest_api(
            f"{base}/paged",
            auth_type="api_key",
            auth_token="secret-k",
            pagination_mode="page",
            page_size_param="size",
            page_size=2,
            data_path="data.items",
            lan_allowlist=["127.0.0.1"],
        )
        assert res2.columns == ["sku", "qty"]
        assert res2.rows == [["A", 5], ["B", 7], ["C", 9]]
        assert seen_api_keys == ["secret-k", "secret-k"]

        # Cursor pagination + M script roundtrip
        q = PowerQueryDefinition(
            name="CursorApi",
            source_kind="rest_api",
            source_params={
                "url": f"{base}/cursor-items",
                "pagination_mode": "cursor",
                "cursor_param": "cur",
                "cursor_path": "meta.next_cursor",
                "data_path": "items",
                "lan_allowlist": ["127.0.0.1"],
            },
        )
        m = render_m_script(q)
        assert "Rest.Contents(" in m
        parsed = parse_m_script("CursorApi", m)
        assert evaluate_query(parsed).rows == [[10], [20]]
    finally:
        srv.shutdown()
        srv.server_close()


class _FakeOdbc32Dll:
    """Deterministic ctypes-compatible fake ``odbc32.dll`` verifying handle lifecycle & SQLGetData."""

    def __init__(self) -> None:
        self.freed_handles: list[tuple[int, int]] = []
        self.disconnected: list[int] = []
        self.connect_attrs: list[tuple[int, int]] = []
        self.executed_sql: list[str] = []
        self.fetch_idx = 0
        self.chunk_calls: dict[int, int] = {}
        self.rows = [
            (42, 12.5, "Alice_" + ("Z" * 1100), True),
            (None, 0.0, "Bob", False),
        ]

    @staticmethod
    def _write_wchar_ptr(ptr: object, text: str, max_chars: int) -> None:
        buf = ctypes.cast(ptr, ctypes.POINTER(ctypes.c_wchar))
        chars = text[: max_chars - 1]
        for i, ch in enumerate(chars):
            buf[i] = ch
        buf[len(chars)] = "\x00"

    @staticmethod
    def _write_wchar_buf(buf: object, text: str) -> None:
        raw = str(text)
        limit = max(1, len(buf) - 1)  # type: ignore[arg-type]
        for i, ch in enumerate(raw[:limit]):
            buf[i] = ch  # type: ignore[index]
        buf[min(len(raw), limit)] = "\x00"  # type: ignore[index]

    def SQLAllocHandle(self, htype, inp, out_ptr):  # noqa: N802, ANN001, ANN202
        ht = int(htype.value)
        out_ptr._obj.value = {1: 101, 2: 202, 3: 303}[ht]
        return 0

    def SQLSetEnvAttr(self, henv, attr, val, slen):  # noqa: N802, ANN001, ANN202
        return 0

    def SQLSetConnectAttrW(self, hdbc, attr, val, slen):  # noqa: N802, ANN001, ANN202
        val_int = val.value if isinstance(val, ctypes.c_void_p) else int(val or 0)
        self.connect_attrs.append((int(attr.value), int(val_int)))
        return 0

    def SQLDriverConnectW(self, hdbc, hwnd, conn_str, len1, out_buf, max_len, len2_ptr, completion):  # noqa: N802, ANN001, ANN202
        self._write_wchar_buf(out_buf, str(conn_str))
        return 0

    def SQLConnectW(self, hdbc, dsn, l1, user, l2, pwd, l3):  # noqa: N802, ANN001, ANN202
        return 0

    def SQLExecDirectW(self, hstmt, sql, slen):  # noqa: N802, ANN001, ANN202
        self.executed_sql.append(str(sql))
        self.fetch_idx = 0
        return 0

    def SQLNumResultCols(self, hstmt, count_ptr):  # noqa: N802, ANN001, ANN202
        count_ptr._obj.value = 4
        return 0

    def SQLDescribeColW(self, hstmt, col_no, name_buf, max_len, nlen_p, type_p, size_p, dec_p, null_p):  # noqa: N802, ANN001, ANN202
        meta = [
            ("Id", 4, 0),
            ("Score", 8, 2),
            ("Notes", -9, 0),
            ("Active", -7, 0),
        ]
        cname, dtype, dec = meta[int(col_no.value) - 1]
        self._write_wchar_buf(name_buf, cname)
        type_p._obj.value = dtype
        dec_p._obj.value = dec
        return 0

    def SQLFetch(self, hstmt):  # noqa: N802, ANN001, ANN202
        if self.fetch_idx >= len(self.rows):
            return 100
        self.fetch_idx += 1
        self.chunk_calls.clear()
        return 0

    def SQLGetData(self, hstmt, col_no, target_type, target_ptr, buf_bytes, ind_ptr):  # noqa: N802, ANN001, ANN202
        row = self.rows[self.fetch_idx - 1]
        c = int(col_no.value)
        val = row[c - 1]
        if val is None:
            ind_ptr._obj.value = -1
            return 0
        sval = ("1" if val else "0") if isinstance(val, bool) else str(val)
        max_chars = int(buf_bytes.value) // ctypes.sizeof(ctypes.c_wchar)
        chunk_idx = self.chunk_calls.get(c, 0)
        self.chunk_calls[c] = chunk_idx + 1
        step = max_chars - 1
        rem = sval[chunk_idx * step :]
        if len(rem) >= max_chars:
            self._write_wchar_ptr(target_ptr, rem[:step], max_chars)
            ind_ptr._obj.value = len(rem) * ctypes.sizeof(ctypes.c_wchar)
            return 1  # SQL_SUCCESS_WITH_INFO ("01004" truncated)
        self._write_wchar_ptr(target_ptr, rem, max_chars)
        ind_ptr._obj.value = len(rem) * ctypes.sizeof(ctypes.c_wchar)
        return 0

    def SQLGetDiagRecW(self, htype, handle, rec_no, state_buf, native_p, msg_buf, max_len, len_p):  # noqa: N802, ANN001, ANN202
        if int(rec_no.value) == 1:
            self._write_wchar_buf(state_buf, "01004")
            self._write_wchar_buf(msg_buf, "String data, right truncation")
            return 0
        return 100

    def SQLDisconnect(self, hdbc):  # noqa: N802, ANN001, ANN202
        self.disconnected.append(int(hdbc.value))
        return 0

    def SQLFreeHandle(self, htype, handle):  # noqa: N802, ANN001, ANN202
        val = handle.value if isinstance(handle, ctypes.c_void_p) else int(handle)
        self.freed_handles.append((int(htype.value), int(val)))
        return 0


def test_from_odbc_readonly_sql_guards_ctypes_client_and_pyodbc():
    # Read-only SQL validation guards
    assert validate_readonly_sql("SELECT id, 'DROP TABLE x' AS txt FROM sales -- INSERT")
    assert validate_readonly_sql("WITH cte AS (SELECT 1 AS a) SELECT * FROM cte;")
    for bad in (
        "",
        "DROP TABLE sales",
        "INSERT INTO sales VALUES (1)",
        "UPDATE sales SET qty = 0",
        "DELETE FROM sales",
        "SELECT * INTO evil_tbl FROM sales",
        "SELECT 1; DELETE FROM sales",
        "WITH d AS (DELETE FROM sales RETURNING *) SELECT * FROM d",
        "EXEC xp_cmdshell 'whoami'",
    ):
        with pytest.raises(ValueError):
            validate_readonly_sql(bad)

    # Real Windows inbox odbc32.dll driver/DSN discovery (zero extra dependencies)
    if sys.platform == "win32":
        drivers = list_odbc_drivers()
        dsns = list_odbc_dsns()
        assert isinstance(drivers, list) and len(drivers) >= 1
        assert isinstance(dsns, list)

    # Full ctypes handle lifecycle, read-only attribute, multi-chunk truncation & credentials
    fake_dll = _FakeOdbc32Dll()
    seen_conns: list[tuple[str, str, str, str]] = []
    orig_driver_conn = fake_dll.SQLDriverConnectW
    orig_sql_conn = fake_dll.SQLConnectW

    def _spy_driver(hdbc, hwnd, conn_str, *rest):  # noqa: ANN001, ANN202
        seen_conns.append(("driver", str(conn_str), "", ""))
        return orig_driver_conn(hdbc, hwnd, conn_str, *rest)

    def _spy_sql(hdbc, dsn_s, l1, user_s, l2, pwd_s, l3):  # noqa: ANN001, ANN202
        seen_conns.append(("dsn", str(dsn_s), str(user_s), str(pwd_s)))
        return orig_sql_conn(hdbc, dsn_s, l1, user_s, l2, pwd_s, l3)

    fake_dll.SQLDriverConnectW = _spy_driver  # type: ignore[method-assign]
    fake_dll.SQLConnectW = _spy_sql  # type: ignore[method-assign]

    cols, rows = query_odbc(
        "DRIVER={ODBC Driver 17 for SQL Server};SERVER=localhost;",
        "SELECT Id, Score, Notes, Active FROM dbo.Items",
        username="ro_user",
        password="p;w=1",
        odbc_dll=fake_dll,
    )
    assert cols == ["Id", "Score", "Notes", "Active"]
    assert rows[0] == [42, 12.5, "Alice_" + ("Z" * 1100), True]
    assert rows[1] == [None, 0.0, "Bob", False]
    assert seen_conns[0][0] == "driver" and "UID=ro_user;" in seen_conns[0][1] and "PWD={p;w=1};" in seen_conns[0][1]
    assert (101, 1) in fake_dll.connect_attrs  # SQL_ATTR_ACCESS_MODE = SQL_MODE_READ_ONLY
    assert fake_dll.disconnected == [202]
    assert fake_dll.freed_handles == [(3, 303), (2, 202), (1, 101)]

    # M roundtrip with from_odbc + secret redaction in M + DSN credential preservation + pyodbc backend
    q = PowerQueryDefinition(
        name="SqlQ",
        source_kind="odbc",
        source_params={"dsn": "SalesDSN", "sql": "SELECT Id, Amount FROM Orders", "username": "alice", "password": "pw_secret"},
    )
    m = render_m_script(q)
    assert 'Odbc.Query("DSN=SalesDSN;", "SELECT Id, Amount FROM Orders")' in m
    assert "pw_secret" not in m
    parsed = parse_m_script("SqlQ", m)
    assert parsed.source_kind == "odbc"
    assert parsed.source_params.get("dsn") == "SalesDSN"
    assert "connection_string" not in parsed.source_params
    seen_conns.clear()
    query_odbc(
        str(parsed.source_params.get("connection_string", "")),
        str(parsed.source_params["sql"]),
        dsn=parsed.source_params.get("dsn"),
        username=parsed.source_params.get("username"),
        password="pw_secret",
        odbc_dll=fake_dll,
    )
    assert seen_conns == [("dsn", "SalesDSN", "alice", "pw_secret")]

    fake_pyodbc = types.SimpleNamespace()

    class _FakeCur:
        description = [("Id",), ("Amount",)]

        def execute(self, sql):  # noqa: ANN001, ANN202
            assert sql == "SELECT Id, Amount FROM Orders"

        def fetchmany(self, n):  # noqa: ANN001, ANN202
            return [(7, 99.5)]

        def close(self):  # noqa: ANN202
            pass

    class _FakeConn:
        def cursor(self):  # noqa: ANN202
            return _FakeCur()

        def close(self):  # noqa: ANN202
            pass

    def _connect(conn_str, **kwargs):  # noqa: ANN001, ANN202
        assert kwargs.get("readonly") is True
        return _FakeConn()

    fake_pyodbc.connect = _connect
    p_cols, p_rows = query_odbc(
        "",
        "SELECT Id, Amount FROM Orders",
        dsn="SalesDSN",
        backend="pyodbc",
        pyodbc_mod=fake_pyodbc,
    )
    assert p_cols == ["Id", "Amount"]
    assert p_rows == [[7, 99.5]]

    # Also verify public from_odbc refuses mutating SQL before connecting
    with pytest.raises(ValueError, match="read-only|Mutating"):
        from_odbc("DSN=Any;", "DELETE FROM Orders")


def test_refresh_all_dependency_pipeline_shortcut_undo_ooxml_directwrite_and_oracle(
    qapp, qt_warnings, tmp_path: Path
):
    ext_fact = tmp_path / "ext_fact.xlsx"
    b_fact = WorkbookBridge()
    b_fact.set_range_inputs(
        [
            (0, 0, "ProdId"),
            (0, 1, "Qty"),
            (0, 2, "Price"),
            (1, 0, "P1"),
            (1, 1, "2"),
            (1, 2, "50"),
            (2, 0, "P2"),
            (2, 1, "3"),
            (2, 2, "80"),
        ],
        sheet="Sheet1",
    )
    b_fact.save_xlsx(ext_fact)

    dim_csv = tmp_path / "ext_dim.csv"
    dim_csv.write_text("ProdId,Category,Cost\nP1,Audio,30\nP2,Video,50\n", encoding="utf-8")

    win = ExcelMainWindow()
    b = win.bridge

    # Query 1: FactSales loaded to sheet + Excel Table, then added to Data Model
    q_fact = PowerQueryDefinition(
        name="FactSalesQ",
        source_kind="excel_workbook",
        source_params={"path": str(ext_fact), "sheet": "Sheet1"},
        target_sheet="FactSales",
        table_name="FactSalesTbl",
        create_table=True,
    )
    load_query_to_sheet(b, q_fact, persist=True)
    b.import_sheet_to_data_model("FactSales", sheet="FactSales", range_ref="A1:C3", has_headers=True)

    # Query 2: DimProduct loaded directly to Data Model (connection-only -> Data Model)
    q_dim = PowerQueryDefinition(
        name="DimProductQ",
        source_kind="csv",
        source_params={"path": str(dim_csv)},
        target_sheet="",
        create_table=False,
        load_to_model=True,
        model_table="DimProduct",
    )
    load_query_to_sheet(b, q_dim, persist=True)

    b.add_model_relationship("FactSales", "ProdId", "DimProduct", "ProdId")
    b.add_dax_calculated_column(
        "FactSales",
        "Profit",
        "FactSales[Qty] * (FactSales[Price] - RELATED(DimProduct[Cost]))",
    )
    b.set_dax_measure("TotalProfit", "FactSales", "SUM(FactSales[Profit])")
    # Initial profit: P1 = 2*(50-30)=40, P2 = 3*(80-50)=90 => 130
    assert abs(b.evaluate_dax_measure("TotalProfit") - 130.0) < 1e-6

    # Star-schema PivotTable + Formula + Chart + Sparkline downstream of Data Model
    b.add_sheet("Report")
    b.create_pivot_table(
        dest_sheet="Report",
        top_left="A1",
        source_model_table="FactSales",
        name="ModelPivot",
        fields=[{"name": "DimProduct[Category]", "orientation": "row"}],
        data_fields=[{"measure_name": "TotalProfit", "caption": "TotalProfit"}],
    )
    audio_row = next(
        r for r in range(0, 6) if b.get_cell_value(r, 0, sheet="Report") == "Audio"
    )
    first_data_row_1based = audio_row + 1
    b.set_range_inputs([(0, 4, f"=B{first_data_row_1based}")], sheet="Report")
    chart = b.create_chart_from_selection(
        audio_row - 1,
        0,
        audio_row + 1,
        1,
        chart_type="column_clustered",
        has_headers=True,
        sheet="Report",
        title="Profit By Category",
    )
    b.create_sparkline_group(
        f"Report!B{first_data_row_1based}:B{first_data_row_1based + 1}",
        "Report!F2",
        spark_type="column",
        sheet="Report",
    )
    b.recalculate()
    assert b.get_cell_value(0, 4, sheet="Report") == 40.0
    snap_before = b.evaluate_chart_snapshot(int(chart["id"]))
    assert snap_before["series"][0]["values"] == [40.0, 90.0]

    # Now mutate external workbook (add new row + bump P1 Qty) AND external CSV (lower P1 Cost)
    b_fact2 = WorkbookBridge()
    b_fact2.set_range_inputs(
        [
            (0, 0, "ProdId"),
            (0, 1, "Qty"),
            (0, 2, "Price"),
            (1, 0, "P1"),
            (1, 1, "4"),
            (1, 2, "50"),
            (2, 0, "P2"),
            (2, 1, "3"),
            (2, 2, "80"),
            (3, 0, "P1"),
            (3, 1, "1"),
            (3, 2, "60"),
        ],
        sheet="Sheet1",
    )
    b_fact2.save_xlsx(ext_fact)
    dim_csv.write_text("ProdId,Category,Cost\nP1,Audio,20\nP2,Video,50\n", encoding="utf-8")

    # Trigger Ctrl+Alt+F5 on the main window -> Full DAG Refresh in one atomic undo_group!
    QTest.keyClick(
        win,
        Qt.Key.Key_F5,
        Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier,
    )
    qapp.processEvents()

    # Verify FactSales resized cleanly, Data Model & RELATED updated (Audio: 4*30 + 1*40 = 160; Video: 90 => 250)
    assert b.get_cell_value(3, 2, sheet="FactSales") == 60
    assert abs(b.evaluate_dax_measure("TotalProfit") - 250.0) < 1e-6

    # PivotTable materialized cells + Chart snapshot updated automatically
    pt_vals = {
        b.get_cell_value(r, 0, sheet="Report"): b.get_cell_value(r, 1, sheet="Report")
        for r in range(1, 6)
    }
    assert pt_vals.get("Audio") == 160.0
    assert pt_vals.get("Video") == 90.0
    assert b.get_cell_value(0, 4, sheet="Report") == 160.0
    snap_after = b.evaluate_chart_snapshot(int(chart["id"]))
    assert snap_after["series"][0]["values"] == [160.0, 90.0]
    assert "2 query(s)" in win.status_bar.notice_label.text()
    assert "PivotTable(s)" in win.status_bar.notice_label.text()

    # Single atomic undo rolls back the entire dependency refresh
    assert b.undo() is True
    assert b.get_cell_value(3, 2, sheet="FactSales") is None
    assert abs(b.evaluate_dax_measure("TotalProfit") - 130.0) < 1e-6

    # Redo cleanly restores refreshed state & persists through OOXML roundtrip
    assert b.redo() is True
    assert abs(b.evaluate_dax_measure("TotalProfit") - 250.0) < 1e-6
    saved_xlsx = tmp_path / "phase11d_roundtrip.xlsx"
    b.save_xlsx(saved_xlsx)
    reopened = WorkbookBridge()
    reopened.load_xlsx(saved_xlsx)
    loaded_qs = load_queries_from_workbook(reopened)
    assert {q.name for q in loaded_qs} == {"FactSalesQ", "DimProductQ"}
    assert abs(reopened.evaluate_dax_measure("TotalProfit") - 250.0) < 1e-6
    caches = reopened.list_pivot_caches()
    assert len(caches) == 1
    assert caches[0]["source_model_table"] == "FactSales"
    assert caches[0]["source_range"] is None

    # Verify PowerQueryDialog preserves existing query advanced parameters, model_table, and empty target_sheet
    edit_rest_q = PowerQueryDefinition(
        name="RestEditQ",
        source_kind="rest_api",
        source_params={
            "url": "https://api.example.com/v1/orders",
            "auth_type": "bearer",
            "auth_token": "tok-1",
            "headers": {"X-Env": "prod"},
            "pagination_mode": "next_link",
            "lan_allowlist": ["10.0.0.5"],
        },
        target_sheet="",
        load_to_model=True,
        model_table="OrdersModel",
    )
    dlg_rest = PowerQueryDialog(b, query=edit_rest_q, parent=win)
    rebuilt_rest = dlg_rest._build_query_def()
    assert rebuilt_rest.target_sheet == ""
    assert rebuilt_rest.load_to_model is True
    assert rebuilt_rest.model_table == "OrdersModel"
    assert rebuilt_rest.source_params["pagination_mode"] == "next_link"
    assert rebuilt_rest.source_params["headers"] == {"X-Env": "prod"}
    assert rebuilt_rest.source_params["lan_allowlist"] == ["10.0.0.5"]
    assert "tok-1" not in dlg_rest.m_editor.toPlainText()
    dlg_rest.close()

    dlg_odbc = PowerQueryDialog(b, initial_kind="odbc", parent=win)
    dlg_odbc.source_edit.setText("SalesDSN")
    dlg_odbc.extra_edit.setText('{"sql": "SELECT Id FROM Sales", "username": "alice"}')
    rebuilt_odbc = dlg_odbc._build_query_def()
    assert rebuilt_odbc.source_params.get("dsn") == "SalesDSN"
    assert "connection_string" not in rebuilt_odbc.source_params
    assert rebuilt_odbc.source_params.get("username") == "alice"
    dlg_odbc.close()

    # Verify Ribbon data.get_data split menu + dialogs + DirectWrite <= 1200px width
    win.ribbon.select_tab("Data")
    qapp.processEvents()
    get_btn = win.ribbon.command_button("data.get_data")
    assert get_btn is not None and get_btn.menu() is not None
    get_btn.menu().aboutToShow.emit()
    menu_labels = [a.text() for a in get_btn.menu().actions() if a.text()]
    assert any("Spreadsheet" in lbl or "ODS Workbook" in lbl for lbl in menu_labels)
    assert any("ODBC" in lbl for lbl in menu_labels)
    assert any("REST API" in lbl for lbl in menu_labels)

    dlg = PowerQueryDialog(b, initial_kind="excel_workbook", parent=win)
    dlg.source_edit.setText(str(ext_fact))
    dlg.extra_edit.setText("Sheet1")
    dlg.target_sheet_edit.setText("DlgExt")
    assert dlg.refresh_preview() is not None
    dlg.close()

    qconn = QueriesConnectionsDialog(b, parent=win)
    qconn.refresh_all()
    assert "Refreshed 2 query(s)" in qconn.status_lbl.text()
    qconn.close()

    # Windows DirectWrite Ribbon width check <= 1200px (preserve worktree PYTHONPATH)
    wt_root = str(Path(__file__).resolve().parents[2])
    dw_env = {k: v for k, v in os.environ.items() if k != "QT_QPA_PLATFORM"}
    dw_probe = subprocess.run(
        [
            sys.executable,
            "-c",
            (
                "from PySide6.QtWidgets import QApplication; "
                "from hms_excel.app import ExcelMainWindow; "
                "app = QApplication([]); "
                "w = ExcelMainWindow(); "
                "w.ribbon.select_tab('Data'); "
                "app.processEvents(); "
                "rw = w.ribbon.minimumSizeHint().width(); "
                "dw = w.ribbon._stack.currentWidget().minimumSizeHint().width(); "
                "w.close(); "
                "assert rw <= 1200 and dw <= 1200, f'TabData overflow: ribbon={rw}, page={dw}'"
            ),
        ],
        cwd=wt_root,
        env=dw_env,
        capture_output=True,
        text=True,
        timeout=30,
    )
    assert dw_probe.returncode == 0, dw_probe.stderr or dw_probe.stdout

    # Live EXCEL.EXE 16.0 interoperability check on saved Phase 11D OOXML artifact
    from tests.oracle.run_differential import excel_app, is_excel_com_available

    if is_excel_com_available():
        with excel_app() as xl:
            wb_com = xl.Workbooks.Open(str(saved_xlsx.resolve()), ReadOnly=True)
            try:
                assert int(wb_com.Worksheets("FactSales").ListObjects.Count) >= 1
                assert float(wb_com.Worksheets("FactSales").Range("C4").Value) == 60.0
                assert int(wb_com.Worksheets("Report").PivotTables().Count) >= 1
                assert int(wb_com.Worksheets("Report").ChartObjects().Count) >= 1
            finally:
                wb_com.Close(False)

    win.close()
    assert not qt_warnings, f"Unexpected Qt warnings: {qt_warnings}"
