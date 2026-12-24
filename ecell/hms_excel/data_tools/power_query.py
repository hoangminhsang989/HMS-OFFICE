"""Power Query / Get & Transform M-subset engine, connectors, and OOXML customXml store."""

from __future__ import annotations

import ast
import codecs
import csv
from dataclasses import dataclass, field
import datetime as dt
from html.parser import HTMLParser
import io
import json
import os
from pathlib import Path
import re
import sqlite3
import threading
from typing import Any, Callable
from urllib.parse import parse_qs, quote, unquote, urlencode, urljoin, urlparse
from urllib.request import url2pathname
import xml.etree.ElementTree as ET

from hms_excel.net_security import safe_http_fetch, validate_web_url as _validate_web_url

_MAX_WEB_BYTES = 16 * 1024 * 1024
_MAX_COMBINE_FILES = 512
_EXCEL_WORKBOOK_EXTS = frozenset({".xlsx", ".xlsm", ".xlsb", ".xls", ".xltx", ".xltm", ".ods"})
_TEXT_TABLE_EXTS = frozenset({".csv", ".tsv", ".txt"})
_STANDARD_SENSITIVE_HEADERS = frozenset(
    {"authorization", "proxy-authorization", "cookie", "cookie2", "x-api-key", "api-key", "x-auth-token"}
)
_SECRET_SOURCE_KEYS = frozenset({"password", "auth_token"})
CUSTOM_XML_NS = "urn:hms-ecell:power-query:v1"
CUSTOM_XML_ITEM_PART = "customXml/item1.xml"
CUSTOM_XML_PROPS_PART = "customXml/itemProps1.xml"
CUSTOM_XML_RELS_PART = "customXml/_rels/item1.xml.rels"
REL_CUSTOM_XML = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml"
REL_CUSTOM_XML_PROPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps"
CT_CUSTOM_XML_PROPS = "application/vnd.openxmlformats-officedocument.customXmlProperties+xml"
QUERY_ITEM_UUID = "{A8F7E3C2-1D4B-49A0-92E1-6C5B4D3E2F10}"


class QueryCancelledError(RuntimeError):
    """Raised when an asynchronous Power Query evaluation or refresh is cancelled."""


def _check_cancelled(cancel_event: threading.Event | None) -> None:
    if cancel_event is not None and cancel_event.is_set():
        raise QueryCancelledError("Power Query operation cancelled by user")


@dataclass
class TabularData:
    """In-memory tabular result produced by a Power Query source or transform step."""

    columns: list[str]
    rows: list[list[Any]]

    def copy(self) -> "TabularData":
        return TabularData(columns=list(self.columns), rows=[list(r) for r in self.rows])

    def col_index(self, name: str) -> int:
        try:
            return self.columns.index(name)
        except ValueError as exc:
            low = name.lower()
            for idx, c in enumerate(self.columns):
                if c.lower() == low:
                    return idx
            raise KeyError(f"Column not found in query table: {name!r}") from exc


@dataclass
class QueryStep:
    """Single named transformation step inside a Power Query pipeline."""

    op: str
    params: dict[str, Any] = field(default_factory=dict)
    name: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {"op": self.op, "params": self.params, "name": self.name}

    @classmethod
    def from_dict(cls, raw: dict[str, Any]) -> "QueryStep":
        return cls(
            op=str(raw["op"]),
            params=dict(raw.get("params", {})),
            name=str(raw.get("name", "")),
        )


@dataclass
class PowerQueryDefinition:
    """Serializable workbook query definition stored in ``customXml/item1.xml``."""

    name: str
    source_kind: str
    source_params: dict[str, Any] = field(default_factory=dict)
    steps: list[QueryStep] = field(default_factory=list)
    target_sheet: str = ""
    target_row: int = 0
    target_col: int = 0
    table_name: str = ""
    create_table: bool = True
    m_code: str = ""
    load_to_model: bool = False
    model_table: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "source_kind": self.source_kind,
            "source_params": self.source_params,
            "steps": [s.to_dict() for s in self.steps],
            "target_sheet": self.target_sheet,
            "target_row": int(self.target_row),
            "target_col": int(self.target_col),
            "table_name": self.table_name,
            "create_table": bool(self.create_table),
            "m_code": self.m_code or render_m_script(self),
            "load_to_model": bool(self.load_to_model),
            "model_table": self.model_table,
        }

    @classmethod
    def from_dict(cls, raw: dict[str, Any]) -> "PowerQueryDefinition":
        return cls(
            name=str(raw["name"]),
            source_kind=str(raw["source_kind"]),
            source_params=dict(raw.get("source_params", {})),
            steps=[QueryStep.from_dict(s) for s in raw.get("steps", [])],
            target_sheet=str(raw.get("target_sheet", "")),
            target_row=int(raw.get("target_row", 0)),
            target_col=int(raw.get("target_col", 0)),
            table_name=str(raw.get("table_name", "")),
            create_table=bool(raw.get("create_table", True)),
            m_code=str(raw.get("m_code", "")),
            load_to_model=bool(raw.get("load_to_model", False)),
            model_table=str(raw.get("model_table", "")),
        )


# ---------------------------------------------------------------------------
# Connectors
# ---------------------------------------------------------------------------


def _decode_bytes_smart(raw: bytes, encoding: str = "auto") -> str:
    if encoding and encoding.lower() != "auto":
        return raw.decode(encoding)
    if raw.startswith(codecs.BOM_UTF8):
        return raw[3:].decode("utf-8")
    if raw.startswith(codecs.BOM_UTF16_LE):
        return raw[2:].decode("utf-16-le")
    if raw.startswith(codecs.BOM_UTF16_BE):
        return raw[2:].decode("utf-16-be")
    for enc in ("utf-8", "cp1258", "cp1252", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def _auto_parse_scalar(val: Any) -> Any:
    if not isinstance(val, str):
        return val
    s = val.strip()
    if s == "":
        return None
    low = s.lower()
    if low == "true":
        return True
    if low == "false":
        return False
    if re.fullmatch(r"[+-]?\d+", s):
        try:
            return int(s)
        except ValueError:
            pass
    if re.fullmatch(r"[+-]?(?:\d+\.\d*|\.\d+)(?:[eE][+-]?\d+)?", s):
        try:
            return float(s)
        except ValueError:
            pass
    return val


def _dedupe_headers(raw_headers: list[Any]) -> list[str]:
    seen: dict[str, int] = {}
    out: list[str] = []
    for idx, h in enumerate(raw_headers):
        base = str(h).strip() if h is not None and str(h).strip() else f"Column{idx + 1}"
        count = seen.get(base, 0) + 1
        seen[base] = count
        out.append(base if count == 1 else f"{base}_{count}")
    return out


def _pad_rows(rows: list[list[Any]], width: int) -> list[list[Any]]:
    return [
        (r[:width] + [None] * max(0, width - len(r)))
        for r in rows
    ]


def from_csv(
    path_or_text: str | Path,
    *,
    delimiter: str | None = None,
    encoding: str = "auto",
    has_header: bool = True,
    inline: bool = False,
) -> TabularData:
    """Connect to a CSV/TSV file (or inline CSV text) and return a normalized table."""
    if inline:
        text = str(path_or_text)
    else:
        raw = Path(path_or_text).read_bytes()
        text = _decode_bytes_smart(raw, encoding)

    if delimiter is None:
        sample = "\n".join(text.splitlines()[:10])
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
            delim = dialect.delimiter
        except csv.Error:
            delim = "\t" if "\t" in sample and "," not in sample else ","
    else:
        delim = delimiter

    parsed = list(csv.reader(io.StringIO(text), delimiter=delim))
    if not parsed:
        return TabularData(columns=[], rows=[])
    width = max(len(r) for r in parsed)
    norm = _pad_rows(parsed, width)
    if has_header:
        cols = _dedupe_headers(norm[0])
        body = [[_auto_parse_scalar(v) for v in row] for row in norm[1:]]
    else:
        cols = [f"Column{i + 1}" for i in range(width)]
        body = [[_auto_parse_scalar(v) for v in row] for row in norm]
    return TabularData(columns=cols, rows=body)


def _flatten_json_obj(obj: Any, prefix: str = "") -> dict[str, Any]:
    out: dict[str, Any] = {}
    if isinstance(obj, dict):
        for k, v in obj.items():
            key = f"{prefix}.{k}" if prefix else str(k)
            if isinstance(v, dict):
                out.update(_flatten_json_obj(v, key))
            elif isinstance(v, list):
                out[key] = json.dumps(v, ensure_ascii=False)
            else:
                out[key] = v
    else:
        out[prefix or "Value"] = obj
    return out


def from_json(
    path_or_json: str | Path,
    *,
    record_path: str | None = None,
    inline: bool = False,
) -> TabularData:
    """Connect to a JSON file or payload, flattening records into columns."""
    if inline:
        data = json.loads(str(path_or_json))
    else:
        p = Path(path_or_json)
        raw = p.read_bytes() if p.exists() else None
        if raw is not None:
            data = json.loads(_decode_bytes_smart(raw))
        else:
            data = json.loads(str(path_or_json))

    if record_path:
        for seg in record_path.split("."):
            if isinstance(data, dict) and seg in data:
                data = data[seg]
            else:
                raise KeyError(f"JSON record_path segment not found: {seg!r}")

    if isinstance(data, dict):
        # Single record or wrapped single list key
        list_vals = [v for v in data.values() if isinstance(v, list)]
        if len(list_vals) == 1 and all(isinstance(x, dict) for x in list_vals[0]):
            records = list_vals[0]
        else:
            records = [data]
    elif isinstance(data, list):
        records = data
    else:
        return TabularData(columns=["Value"], rows=[[data]])

    if not records:
        return TabularData(columns=[], rows=[])

    if all(not isinstance(r, dict) for r in records):
        return TabularData(columns=["Value"], rows=[[r] for r in records])

    flat_rows = [_flatten_json_obj(r) for r in records]
    col_order: list[str] = []
    seen: set[str] = set()
    for fr in flat_rows:
        for k in fr.keys():
            if k not in seen:
                seen.add(k)
                col_order.append(k)
    rows = [[fr.get(c) for c in col_order] for fr in flat_rows]
    return TabularData(columns=_dedupe_headers(col_order), rows=rows)


class _HtmlTableParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.tables: list[list[list[str]]] = []
        self._cur_table: list[list[str]] | None = None
        self._cur_row: list[str] | None = None
        self._cur_cell: list[str] | None = None
        self._table_depth = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        del attrs
        t = tag.lower()
        if t == "table":
            self._table_depth += 1
            if self._table_depth == 1:
                self._cur_table = []
        elif self._table_depth == 1:
            if t == "tr":
                self._cur_row = []
            elif t in ("td", "th") and self._cur_row is not None:
                self._cur_cell = []

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in ("td", "th") and self._table_depth == 1 and self._cur_cell is not None:
            txt = " ".join("".join(self._cur_cell).split())
            if self._cur_row is not None:
                self._cur_row.append(txt)
            self._cur_cell = None
        elif t == "tr" and self._table_depth == 1 and self._cur_row is not None:
            if self._cur_table is not None and any(cell != "" for cell in self._cur_row):
                self._cur_table.append(self._cur_row)
            self._cur_row = None
        elif t == "table":
            if self._table_depth == 1 and self._cur_table is not None:
                self.tables.append(self._cur_table)
                self._cur_table = None
            self._table_depth = max(0, self._table_depth - 1)

    def handle_data(self, data: str) -> None:
        if self._table_depth == 1 and self._cur_cell is not None:
            self._cur_cell.append(data)


def from_html_table(
    path_or_html: str | Path,
    *,
    table_index: int = 0,
    has_header: bool = True,
    inline: bool = False,
) -> TabularData:
    """Extract an HTML `<table>` into a normalized ``TabularData``."""
    if inline:
        html = str(path_or_html)
    else:
        p = Path(path_or_html)
        html = _decode_bytes_smart(p.read_bytes()) if p.exists() else str(path_or_html)
    parser = _HtmlTableParser()
    parser.feed(html)
    if table_index < 0 or table_index >= len(parser.tables):
        raise ValueError(f"HTML table index {table_index} out of range (found {len(parser.tables)})")
    tbl = parser.tables[table_index]
    if not tbl:
        return TabularData(columns=[], rows=[])
    width = max(len(r) for r in tbl)
    norm = _pad_rows(tbl, width)
    if has_header:
        cols = _dedupe_headers(norm[0])
        body = [[_auto_parse_scalar(v) for v in row] for row in norm[1:]]
    else:
        cols = [f"Column{i + 1}" for i in range(width)]
        body = [[_auto_parse_scalar(v) for v in row] for row in norm]
    return TabularData(columns=cols, rows=body)


def from_sqlite(db_path: str | Path, sql_or_table: str) -> TabularData:
    """Execute a read-only SELECT/table query against a local SQLite database."""
    from hms_excel.data_tools.odbc_connector import strip_sql_comments_and_literals

    resolved = Path(db_path).resolve()
    if not resolved.exists():
        raise FileNotFoundError(f"SQLite database not found: {resolved}")
    q = sql_or_table.strip()
    if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", q):
        stmt = f'SELECT * FROM "{q}"'
    else:
        stripped = strip_sql_comments_and_literals(q).strip()
        upper = stripped.lstrip("(").upper()
        if not (upper.startswith("SELECT") or upper.startswith("WITH")):
            raise ValueError("SQLite Power Query connector permits SELECT / WITH read-only queries only")
        if ";" in stripped.rstrip(";"):
            raise ValueError("Multiple SQL statements are not allowed in Power Query SQLite connector")
        stmt = q.rstrip().rstrip(";")

    uri = f"{resolved.as_uri()}?mode=ro"
    conn = sqlite3.connect(uri, uri=True)
    try:
        cur = conn.execute(stmt)
        cols = [str(desc[0]) for desc in (cur.description or [])]
        rows = [list(r) for r in cur.fetchall()]
        return TabularData(columns=_dedupe_headers(cols), rows=rows)
    finally:
        conn.close()


def from_folder(dir_path: str | Path, *, glob_pattern: str = "*") -> TabularData:
    """List files in a directory matching ``glob_pattern``."""
    base = Path(dir_path)
    if not base.is_dir():
        raise NotADirectoryError(f"Folder not found: {base}")
    rows: list[list[Any]] = []
    for entry in sorted(base.glob(glob_pattern), key=lambda p: p.name.lower()):
        if not entry.is_file():
            continue
        st = entry.stat()
        mtime = dt.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
        rows.append(
            [
                entry.name,
                entry.suffix.lower(),
                mtime,
                int(st.st_size),
                str(entry.parent),
                str(entry),
            ]
        )
    return TabularData(
        columns=["Name", "Extension", "DateModified", "SizeBytes", "FolderPath", "FullPath"],
        rows=rows,
    )


def from_web(
    url: str,
    *,
    fmt: str = "auto",
    table_index: int = 0,
    timeout: float = 10.0,
    allow_file: bool = False,
    allow_private_network: bool = False,
    lan_allowlist: list[str] | tuple[str, ...] | None = None,
    max_bytes: int = _MAX_WEB_BYTES,
    cancel_event: threading.Event | None = None,
) -> TabularData:
    """Fetch HTTP(S) resource safely (with redirect, DNS-pinned SSRF, and byte-size guards) and parse tabular data."""
    _check_cancelled(cancel_event)
    cap = max(1, int(max_bytes))
    parsed = urlparse(url)
    if parsed.scheme.lower() == "file":
        _validate_web_url(
            url,
            allow_file=allow_file,
            allow_private_network=allow_private_network,
            lan_allowlist=lan_allowlist,
        )
        local_path = Path(url2pathname(unquote(parsed.path)))
        raw = local_path.read_bytes()
        if len(raw) > cap:
            raise ValueError(f"Web response exceeded max allowed size of {cap} bytes")
        ctype = ""
    else:
        raw, hdrs, _final_url = safe_http_fetch(
            url,
            method="GET",
            timeout=float(timeout),
            max_bytes=cap,
            allow_private_network=allow_private_network,
            lan_allowlist=lan_allowlist,
            user_agent="HMS-ECELL-PowerQuery/1.0",
            cancel_check=lambda: _check_cancelled(cancel_event),
        )
        ctype = hdrs.get("content-type", "").lower()
    text = _decode_bytes_smart(raw)
    kind = fmt.lower()
    if kind == "auto":
        if "json" in ctype or text.lstrip().startswith(("{", "[")):
            kind = "json"
        elif "html" in ctype or "<table" in text.lower():
            kind = "html"
        else:
            kind = "csv"
    if kind == "json":
        return from_json(text, inline=True)
    if kind in ("html", "html_table"):
        return from_html_table(text, table_index=table_index, inline=True)
    return from_csv(text, inline=True)


def _extract_json_dot_path(obj: Any, path: str | None) -> Any:
    if not path:
        return obj
    cur = obj
    for part in str(path).split("."):
        part = part.strip()
        if not part:
            continue
        if isinstance(cur, dict) and part in cur:
            cur = cur[part]
        elif isinstance(cur, list) and part.isdigit():
            idx = int(part)
            if idx < 0 or idx >= len(cur):
                return None
            cur = cur[idx]
        else:
            return None
    return cur


def _append_url_params(url: str, extra_params: dict[str, Any] | None) -> str:
    if not extra_params:
        return url
    existing = {k.lower() for k in parse_qs(urlparse(url).query, keep_blank_values=True)}
    filtered = {
        str(k): str(v)
        for k, v in extra_params.items()
        if v is not None and str(k).lower() not in existing
    }
    if not filtered:
        return url
    sep = "&" if "?" in url else "?"
    return f"{url}{sep}{urlencode(filtered)}"


def _same_origin(url_a: str, url_b: str) -> bool:
    pa = urlparse(url_a)
    pb = urlparse(url_b)
    return (pa.scheme.lower(), pa.netloc.lower()) == (pb.scheme.lower(), pb.netloc.lower())


def _parse_rfc8288_next_link(link_header: str | None, base_url: str) -> str | None:
    if not link_header:
        return None
    for part in link_header.split(","):
        segs = [s.strip() for s in part.split(";")]
        if not segs or not (segs[0].startswith("<") and segs[0].endswith(">")):
            continue
        if any(re.search(r'\brel\s*=\s*"?[^"]*?\bnext\b', s, re.IGNORECASE) for s in segs[1:]):
            return urljoin(base_url, segs[0][1:-1].strip())
    return None


def _records_to_tabular(raw_records: list[Any]) -> TabularData:
    if not raw_records:
        return TabularData(columns=[], rows=[])
    flattened: list[dict[str, Any]] = []
    cols: list[str] = []
    seen: set[str] = set()
    for item in raw_records:
        if isinstance(item, dict):
            flat = _flatten_json_obj(item)
        else:
            flat = {"Value": item}
        for k in flat:
            if k not in seen:
                seen.add(k)
                cols.append(k)
        flattened.append(flat)
    headers = _dedupe_headers(cols)
    rows = [[row.get(k) for k in cols] for row in flattened]
    return TabularData(columns=headers, rows=rows)


def from_rest_api(
    url: str,
    *,
    method: str = "GET",
    headers: dict[str, str] | None = None,
    params: dict[str, Any] | None = None,
    json_body: Any = None,
    auth_type: str = "none",
    auth_token: str | None = None,
    api_key_header: str = "X-API-Key",
    api_key_in: str = "header",
    api_key_param: str = "api_key",
    pagination_mode: str = "none",
    next_link_path: str | None = None,
    page_param: str = "page",
    page_size_param: str | None = None,
    page_size: int | None = None,
    start_page: int = 1,
    cursor_param: str = "cursor",
    cursor_path: str | None = None,
    data_path: str | None = None,
    max_pages: int = 50,
    max_bytes: int = _MAX_WEB_BYTES,
    timeout: float = 15.0,
    allow_private_network: bool = False,
    lan_allowlist: list[str] | tuple[str, ...] | None = None,
    cancel_event: threading.Event | None = None,
) -> TabularData:
    """Fetch JSON REST API endpoints with Bearer/API-Key auth, SSRF guard, and pagination."""
    _check_cancelled(cancel_event)
    http_method = str(method or "GET").strip().upper()
    if http_method not in ("GET", "POST"):
        raise ValueError(f"Unsupported REST HTTP method: {http_method!r}")
    auth_kind = str(auth_type or "none").strip().lower()
    if auth_kind not in ("none", "bearer", "api_key"):
        raise ValueError(f"Unsupported REST auth_type: {auth_type!r}")
    pag_mode = str(pagination_mode or "none").strip().lower()
    if pag_mode not in ("none", "next_link", "page", "cursor"):
        raise ValueError(f"Unsupported REST pagination_mode: {pagination_mode!r}")

    sensitive_header_keys: set[str] = set()
    base_headers: dict[str, str] = {
        "Accept": "application/json",
        "User-Agent": "HMS-ECELL-PowerQuery/1.0",
    }
    for k, v in (headers or {}).items():
        ks = str(k)
        base_headers[ks] = str(v)
        if ks.lower() in _STANDARD_SENSITIVE_HEADERS:
            sensitive_header_keys.add(ks.lower())

    query_auth: dict[str, Any] = {}
    if auth_kind == "bearer" and auth_token:
        base_headers["Authorization"] = f"Bearer {auth_token}"
        sensitive_header_keys.add("authorization")
    elif auth_kind == "api_key" and auth_token:
        if str(api_key_in or "header").strip().lower() == "query":
            query_auth[str(api_key_param or "api_key")] = auth_token
        else:
            hdr_name = str(api_key_header or "X-API-Key")
            base_headers[hdr_name] = auth_token
            sensitive_header_keys.add(hdr_name.lower())

    initial_parsed = urlparse(url)
    initial_origin = (initial_parsed.scheme.lower(), initial_parsed.netloc.lower())
    cap = max(1, int(max_bytes))
    total_pages = max(1, int(max_pages))

    def _fetch_page(target_url: str, page_params: dict[str, Any] | None = None) -> tuple[Any, str | None]:
        _check_cancelled(cancel_event)
        full_url = _append_url_params(target_url, page_params)
        req_headers = dict(base_headers)
        target_p = urlparse(full_url)
        if (target_p.scheme.lower(), target_p.netloc.lower()) != initial_origin and sensitive_header_keys:
            req_headers = {k: v for k, v in req_headers.items() if k.lower() not in sensitive_header_keys}
        body_bytes: bytes | None = None
        if http_method == "POST" and json_body is not None:
            body_bytes = json.dumps(json_body, ensure_ascii=False).encode("utf-8")
            req_headers.setdefault("Content-Type", "application/json")
        raw, resp_headers, resolved_url = safe_http_fetch(
            full_url,
            method=http_method,
            headers=req_headers,
            body=body_bytes,
            timeout=float(timeout),
            max_bytes=cap,
            allow_private_network=allow_private_network,
            lan_allowlist=lan_allowlist,
            user_agent="HMS-ECELL-PowerQuery/1.0",
            sensitive_header_keys=sensitive_header_keys,
            cancel_check=lambda: _check_cancelled(cancel_event),
        )
        link_hdr = resp_headers.get("link")
        text = _decode_bytes_smart(raw)
        try:
            payload = json.loads(text)
        except json.JSONDecodeError as exc:
            raise ValueError(f"REST API did not return valid JSON from {full_url}: {exc}") from exc
        return payload, _parse_rfc8288_next_link(link_hdr, resolved_url)

    def _extract_rows(payload: Any) -> list[Any]:
        target = _extract_json_dot_path(payload, data_path) if data_path else payload
        if target is None:
            return []
        if isinstance(target, list):
            return target
        if isinstance(target, dict):
            for key in ("value", "items", "results", "data", "records", "rows"):
                if isinstance(target.get(key), list):
                    return list(target[key])
            return [target]
        return [{"Value": target}]

    all_records: list[Any] = []
    seen_urls: set[str] = set()
    seen_cursors: set[str] = set()

    if pag_mode == "none":
        merged_params = {**(params or {}), **query_auth}
        payload, _ = _fetch_page(url, merged_params)
        all_records.extend(_extract_rows(payload))
    elif pag_mode == "next_link":
        next_url: str | None = _append_url_params(url, {**(params or {}), **query_auth})
        for _ in range(total_pages):
            _check_cancelled(cancel_event)
            if not next_url or next_url in seen_urls:
                break
            seen_urls.add(next_url)
            payload, hdr_next = _fetch_page(next_url)
            all_records.extend(_extract_rows(payload))
            found_next: Any = None
            if next_link_path:
                found_next = _extract_json_dot_path(payload, next_link_path)
            elif isinstance(payload, dict):
                for key in ("@odata.nextLink", "odata.nextLink", "nextLink", "next_link", "next"):
                    if payload.get(key):
                        found_next = payload[key]
                        break
                if found_next is None and isinstance(payload.get("links"), dict):
                    found_next = payload["links"].get("next")
            if isinstance(found_next, str) and found_next.strip():
                candidate_next = urljoin(next_url, found_next.strip())
                if query_auth and _same_origin(url, candidate_next):
                    next_url = _append_url_params(candidate_next, query_auth)
                else:
                    next_url = candidate_next
            elif hdr_next:
                if query_auth and _same_origin(url, hdr_next):
                    next_url = _append_url_params(hdr_next, query_auth)
                else:
                    next_url = hdr_next
            else:
                break
    elif pag_mode == "page":
        cur_page = int(start_page)
        for _ in range(total_pages):
            _check_cancelled(cancel_event)
            pg_params = {**(params or {}), **query_auth, str(page_param or "page"): cur_page}
            if page_size_param and page_size is not None:
                pg_params[str(page_size_param)] = int(page_size)
            payload, _ = _fetch_page(url, pg_params)
            batch = _extract_rows(payload)
            if not batch:
                break
            all_records.extend(batch)
            if page_size is not None and len(batch) < int(page_size):
                break
            cur_page += 1
    elif pag_mode == "cursor":
        cur_token: str | None = None
        for _ in range(total_pages):
            _check_cancelled(cancel_event)
            pg_params = {**(params or {}), **query_auth}
            if cur_token is not None:
                pg_params[str(cursor_param or "cursor")] = cur_token
            payload, _ = _fetch_page(url, pg_params)
            batch = _extract_rows(payload)
            all_records.extend(batch)
            nxt: Any = None
            if cursor_path:
                nxt = _extract_json_dot_path(payload, cursor_path)
            elif isinstance(payload, dict):
                for k in ("next_cursor", "nextCursor", "cursor"):
                    if payload.get(k):
                        nxt = payload[k]
                        break
                if nxt is None and isinstance(payload.get("meta"), dict):
                    nxt = payload["meta"].get("next_cursor") or payload["meta"].get("nextCursor")
                if nxt is None and isinstance(payload.get("pagination"), dict):
                    nxt = payload["pagination"].get("next_cursor") or payload["pagination"].get("nextCursor")
            if not isinstance(nxt, str) or not nxt.strip() or nxt.strip() in seen_cursors:
                break
            cur_token = nxt.strip()
            seen_cursors.add(cur_token)

    return _records_to_tabular(all_records)


def _col_letters_to_idx(col_str: str) -> int:
    idx = 0
    for ch in col_str.upper():
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _parse_external_range_ref(ref_text: str) -> tuple[str | None, int, int, int, int] | None:
    text = str(ref_text or "").strip()
    if text.startswith("="):
        text = text[1:].strip()
    sheet: str | None = None
    if "!" in text:
        sh_part, coord_part = text.rsplit("!", 1)
        sh_part = sh_part.strip()
        if sh_part.startswith("'") and sh_part.endswith("'") and len(sh_part) >= 2:
            sh_part = sh_part[1:-1].replace("''", "'")
        sheet = sh_part
    else:
        coord_part = text
    parts = coord_part.split(":")
    if len(parts) > 2:
        return None
    m0 = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)", parts[0].strip())
    if not m0:
        return None
    c0 = _col_letters_to_idx(m0.group(1))
    r0 = int(m0.group(2)) - 1
    if len(parts) == 2:
        m1 = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)", parts[1].strip())
        if not m1:
            return None
        c1 = _col_letters_to_idx(m1.group(1))
        r1 = int(m1.group(2)) - 1
    else:
        r1, c1 = r0, c0
    return (sheet, min(r0, r1), min(c0, c1), max(r0, r1), max(c0, c1))


def _normalize_excel_cell(val: Any) -> Any:
    if isinstance(val, float) and val.is_integer():
        return int(val)
    return val


def from_excel_workbook(
    path: str | Path,
    *,
    sheet: str | None = None,
    table: str | None = None,
    named_range: str | None = None,
    range_ref: str | None = None,
    has_headers: bool = True,
    password: str | None = None,
) -> TabularData:
    """Read a worksheet, Excel Table, or Defined Name from an external workbook via Rust core."""
    from hms_excel_core import PyWorkbook

    p = Path(path)
    if not p.is_file():
        raise FileNotFoundError(f"Workbook file not found: {p}")
    wb = PyWorkbook.from_file(str(p), password=password)
    wb.recalculate()

    sheets = wb.sheet_names()
    if not sheets:
        return TabularData(columns=[], rows=[])

    def _canonical_sheet(name: str | None) -> str | None:
        if not name:
            return None
        low = name.strip().lower()
        for s in sheets:
            if s.lower() == low:
                return s
        return None

    def _rows_to_tabular(raw_rows: list[list[Any]]) -> TabularData:
        if not raw_rows:
            return TabularData(columns=[], rows=[])
        width = max((len(r) for r in raw_rows), default=0)
        if width <= 0:
            return TabularData(columns=[], rows=[])
        norm = [[_normalize_excel_cell(r[i] if i < len(r) else None) for i in range(width)] for r in raw_rows]
        if has_headers:
            headers = _dedupe_headers(norm[0])
            data = norm[1:]
        else:
            headers = [f"Column{i + 1}" for i in range(width)]
            data = norm
        return TabularData(columns=headers, rows=data)

    target_sheet: str | None = None
    bounds: tuple[int, int, int, int] | None = None

    if table:
        needle = table.strip().lower()
        match_tbl = next(
            (t for t in wb.list_tables(None) if str(t.get("name", "")).lower() == needle),
            None,
        )
        if match_tbl is None:
            raise ValueError(f"Excel Table {table!r} not found in {p.name}")
        target_sheet = str(match_tbl["sheet"])
        r0, c0, r1, c1 = (int(x) for x in match_tbl["range"])
        tot_rows = int(match_tbl.get("totals_row_count", 0) or 0)
        if tot_rows > 0 and r1 - tot_rows >= r0:
            r1 -= tot_rows
        bounds = (r0, c0, r1, c1)
    elif named_range:
        needle = named_range.strip().lower()
        names = wb.list_defined_names_detailed()
        dn = None
        if sheet:
            dn = next(
                (
                    d
                    for d in names
                    if str(d.get("name", "")).lower() == needle
                    and d.get("scope")
                    and str(d["scope"]).lower() == sheet.strip().lower()
                ),
                None,
            )
        if dn is None:
            dn = next(
                (d for d in names if str(d.get("name", "")).lower() == needle and d.get("scope") is None),
                None,
            ) or next((d for d in names if str(d.get("name", "")).lower() == needle), None)
        if dn is None:
            raise ValueError(f"Defined Name {named_range!r} not found in {p.name}")
        ref_expr = str(dn.get("formula_or_ref", "")).strip()
        parsed_ref = _parse_external_range_ref(ref_expr)
        if parsed_ref is not None:
            ref_sh, r0, c0, r1, c1 = parsed_ref
            target_sheet = _canonical_sheet(ref_sh) or _canonical_sheet(dn.get("scope")) or _canonical_sheet(sheet) or sheets[0]
            bounds = (r0, c0, r1, c1)
        else:
            ctx_sheet = _canonical_sheet(dn.get("scope")) or _canonical_sheet(sheet) or sheets[0]
            expr = ref_expr if ref_expr.startswith("=") else f"={ref_expr}"
            eval_res = wb.evaluate_expression(ctx_sheet, expr)
            if isinstance(eval_res, (list, tuple)):
                matrix: list[list[Any]] = [
                    list(r) if isinstance(r, (list, tuple)) else [r] for r in eval_res
                ]
                return _rows_to_tabular(matrix)
            return _rows_to_tabular([[eval_res]])
    else:
        target_sheet = _canonical_sheet(sheet) if sheet else sheets[0]
        if target_sheet is None:
            raise ValueError(f"Worksheet {sheet!r} not found in {p.name}")
        if range_ref:
            parsed_ref = _parse_external_range_ref(range_ref)
            if parsed_ref is None:
                raise ValueError(f"Invalid external workbook range reference: {range_ref!r}")
            ref_sh, r0, c0, r1, c1 = parsed_ref
            if ref_sh:
                resolved = _canonical_sheet(ref_sh)
                if resolved is None:
                    raise ValueError(f"Worksheet {ref_sh!r} not found in {p.name}")
                target_sheet = resolved
            bounds = (r0, c0, r1, c1)
        else:
            used = wb.used_range(target_sheet)
            if used is None:
                return TabularData(columns=[], rows=[])
            (ur0, uc0), (ur1, uc1) = used
            bounds = (ur0, uc0, ur1, uc1)

    r0, c0, r1, c1 = bounds
    raw_rows = [
        [wb.get_cell_value(target_sheet, r, c) for c in range(c0, c1 + 1)]
        for r in range(r0, r1 + 1)
    ]
    return _rows_to_tabular(raw_rows)


def combine_folder(
    dir_path: str | Path,
    *,
    glob_pattern: str = "*",
    recursive: bool = False,
    sheet: str | None = None,
    table: str | None = None,
    named_range: str | None = None,
    include_source_name: bool = True,
    encoding: str = "auto",
    delimiter: str | None = None,
    password: str | None = None,
) -> TabularData:
    """Batch-read CSV/TSV/JSON/Excel/ODS files in a folder and unify column schemas."""
    root = Path(dir_path)
    if not root.is_dir():
        raise NotADirectoryError(f"Combine folder does not exist: {root}")
    pat = str(glob_pattern or "*").strip() or "*"
    iterator = root.rglob(pat) if recursive else root.glob(pat)
    candidates = sorted(
        (
            f
            for f in iterator
            if f.is_file() and not f.name.startswith("~$")
        ),
        key=lambda f: f.relative_to(root).as_posix().lower(),
    )
    if len(candidates) > _MAX_COMBINE_FILES:
        raise ValueError(f"Combine folder matched {len(candidates)} files (max {_MAX_COMBINE_FILES})")

    unified_cols: list[str] = []
    seen_cols: set[str] = set()
    tagged_rows: list[tuple[str, list[str], list[list[Any]]]] = []

    for f in candidates:
        ext = f.suffix.lower()
        if ext in _TEXT_TABLE_EXTS:
            eff_delim = delimiter if delimiter is not None else ("\t" if ext == ".tsv" else None)
            sub = from_csv(f, delimiter=eff_delim, encoding=encoding, has_header=True)
        elif ext == ".json":
            sub = from_json(f)
        elif ext in _EXCEL_WORKBOOK_EXTS:
            sub = from_excel_workbook(
                f,
                sheet=sheet,
                table=table,
                named_range=named_range,
                has_headers=True,
                password=password,
            )
        else:
            continue
        for c in sub.columns:
            if c not in seen_cols:
                seen_cols.add(c)
                unified_cols.append(c)
        rel_name = f.relative_to(root).as_posix() if recursive else f.name
        tagged_rows.append((rel_name, sub.columns, sub.rows))

    if not tagged_rows:
        return TabularData(columns=[], rows=[])

    src_col_name: str | None = None
    final_cols: list[str] = []
    if include_source_name:
        cand_name = "Source.Name"
        suffix_num = 2
        while cand_name in seen_cols:
            cand_name = f"Source.Name_{suffix_num}"
            suffix_num += 1
        src_col_name = cand_name
        final_cols.append(src_col_name)
    final_cols.extend(unified_cols)

    combined_rows: list[list[Any]] = []
    col_pos = {c: idx for idx, c in enumerate(unified_cols)}
    for src_name, sub_cols, sub_rows in tagged_rows:
        sub_map = [(ci, col_pos[cname]) for ci, cname in enumerate(sub_cols)]
        for r in sub_rows:
            aligned = [None] * len(unified_cols)
            for ci, dest_i in sub_map:
                if ci < len(r):
                    aligned[dest_i] = r[ci]
            if src_col_name is not None:
                combined_rows.append([src_name, *aligned])
            else:
                combined_rows.append(aligned)

    return TabularData(columns=final_cols, rows=combined_rows)


def from_odbc(
    connection_string: str,
    sql: str,
    *,
    dsn: str | None = None,
    username: str | None = None,
    password: str | None = None,
    max_rows: int = 100_000,
    login_timeout: int = 10,
    backend: str = "auto",
) -> TabularData:
    """Run a read-only SQL query against a Windows ODBC driver/DSN using inbox ``odbc32.dll``."""
    from hms_excel.data_tools.odbc_connector import query_odbc

    raw_headers, rows = query_odbc(
        connection_string,
        sql,
        dsn=dsn,
        username=username,
        password=password,
        max_rows=max_rows,
        login_timeout=login_timeout,
        backend=backend,
    )
    if not raw_headers:
        return TabularData(columns=[], rows=[])
    headers = _dedupe_headers(raw_headers)
    return TabularData(columns=headers, rows=_pad_rows(rows, len(headers)))


def from_sheet_range(bridge: Any, sheet: str | None, ref_or_table: str) -> TabularData:
    """Read an ExcelTable or cell range from the live workbook bridge."""
    ref = ref_or_table.strip()
    target_sheet = sheet or bridge.active_sheet()
    for tbl in bridge.list_tables(sheet=None):
        if tbl.get("name", "").lower() == ref.lower():
            ts = str(tbl["sheet"])
            r0, c0, r1, c1 = (int(x) for x in tbl["range"])
            has_totals = bool(tbl.get("show_totals", False))
            end_r = r1 - 1 if has_totals and r1 > r0 else r1
            cols = _dedupe_headers([bridge.get_cell_value(ts, r0, c) for c in range(c0, c1 + 1)])
            rows = [
                [bridge.get_cell_value(ts, r, c) for c in range(c0, c1 + 1)]
                for r in range(r0 + 1, end_r + 1)
            ]
            return TabularData(columns=cols, rows=rows)

    ts, _, ranges = bridge.resolve_reference_targets(ref, _default_sheet=target_sheet)
    if not ranges:
        raise ValueError(f"Invalid sheet reference or table name: {ref_or_table!r}")
    r0, c0, r1, c1 = ranges[0]
    if r0 > r1:
        r0, r1 = r1, r0
    if c0 > c1:
        c0, c1 = c1, c0
    cols = _dedupe_headers([bridge.get_cell_value(ts, r0, c) for c in range(c0, c1 + 1)])
    rows = [
        [bridge.get_cell_value(ts, r, c) for c in range(c0, c1 + 1)]
        for r in range(r0 + 1, r1 + 1)
    ]
    return TabularData(columns=cols, rows=rows)


# ---------------------------------------------------------------------------
# Safe expression evaluator (zero eval/exec)
# ---------------------------------------------------------------------------


def _eval_calculated_expr(expr: str, row_map: dict[str, Any]) -> Any:
    """Safely evaluate `[Col] * 2`, `if [A] > 10 then "Hi" else "Lo"`, and `&` concat."""
    placeholder_map: dict[str, Any] = {}
    counter = 0

    def _sub_bracket(m: re.Match[str]) -> str:
        nonlocal counter
        col_name = m.group(1)
        if col_name not in row_map:
            low = col_name.lower()
            found = next((k for k in row_map if k.lower() == low), None)
            if found is None:
                raise KeyError(f"Unknown column in formula: [{col_name}]")
            val = row_map[found]
        else:
            val = row_map[col_name]
        ident = f"__pq_col_{counter}"
        counter += 1
        placeholder_map[ident] = val
        return ident

    # Support M `if cond then a else b` and `[Col]` tokens strictly outside quoted string literals
    rewritten = re.sub(
        r"""'(?:\\.|[^'])*'|"(?:\\.|[^"])*"|\[([^\]]+)\]""",
        lambda m: _sub_bracket(m) if m.group(1) is not None else m.group(0),
        expr.strip(),
    )
    # Rewrite M ternary `if <cond> then <a> else <b>` cleanly outside quotes
    m_if = re.match(r"(?is)^\s*if\s+(.+?)\s+then\s+(.+?)\s+else\s+(.+)\s*$", rewritten)
    if m_if:
        cond_s, then_s, else_s = m_if.groups()
        rewritten = f"(({then_s}) if ({cond_s}) else ({else_s}))"

    # Parse and evaluate restricted AST; fall back to M expression evaluator for M builtins (`Text.*`, `Date.*`, etc.)
    _FORBIDDEN_PY_NAMES = frozenset(
        {"__import__", "eval", "exec", "open", "getattr", "setattr", "delattr", "globals", "locals", "compile", "__builtins__"}
    )
    try:
        tree = ast.parse(rewritten, mode="eval")
    except SyntaxError:
        from hms_excel.data_tools.m_lang import eval_m_row_expr

        return eval_m_row_expr(expr, row_map)

    for sub in ast.walk(tree):
        if isinstance(sub, ast.Name) and sub.id in _FORBIDDEN_PY_NAMES:
            raise ValueError(f"Function not permitted in M expression: {sub.id}")
        if isinstance(sub, ast.Attribute):
            # Allow M dotted namespaces like Text.Upper / Date.Year via m_lang evaluator, block Python object attrs
            root = sub.value
            while isinstance(root, ast.Attribute):
                root = root.value
            m_namespaces = {"Text", "Date", "DateTime", "Duration", "Number", "Int64", "List", "Record", "Logical", "Value", "Table"}
            if isinstance(root, ast.Name) and root.id in m_namespaces:
                from hms_excel.data_tools.m_lang import eval_m_row_expr

                return eval_m_row_expr(expr, row_map)
            raise ValueError(f"Disallowed M expression node: Attribute")

    funcs: dict[str, Any] = {
        "abs": abs,
        "round": round,
        "min": min,
        "max": max,
        "len": lambda x: len(str(x)) if x is not None else 0,
        "lower": lambda x: str(x).lower() if x is not None else "",
        "upper": lambda x: str(x).upper() if x is not None else "",
        "trim": lambda x: str(x).strip() if x is not None else "",
    }
    consts: dict[str, Any] = {"true": True, "false": False, "null": None, "True": True, "False": False, "None": None}

    def _ev(node: ast.AST) -> Any:
        if isinstance(node, ast.Expression):
            return _ev(node.body)
        if isinstance(node, ast.Constant):
            return node.value
        if isinstance(node, ast.Name):
            if node.id in placeholder_map:
                return placeholder_map[node.id]
            if node.id in consts:
                return consts[node.id]
            from hms_excel.data_tools.m_lang import eval_m_row_expr

            return eval_m_row_expr(expr, row_map)
        if isinstance(node, ast.UnaryOp):
            v = _ev(node.operand)
            if isinstance(node.op, ast.UAdd):
                return +float(v)
            if isinstance(node.op, ast.USub):
                return -float(v)
            if isinstance(node.op, ast.Not):
                return not bool(v)
        if isinstance(node, ast.BinOp):
            lv = _ev(node.left)
            rv = _ev(node.right)
            if isinstance(node.op, ast.BitAnd):
                return f"{'' if lv is None else lv}{'' if rv is None else rv}"
            if isinstance(node.op, ast.Add):
                if isinstance(lv, str) or isinstance(rv, str):
                    return f"{'' if lv is None else lv}{'' if rv is None else rv}"
                return (lv or 0) + (rv or 0)
            if isinstance(node.op, ast.Sub):
                return (lv or 0) - (rv or 0)
            if isinstance(node.op, ast.Mult):
                return (lv or 0) * (rv or 0)
            if isinstance(node.op, ast.Div):
                return (lv or 0) / rv if rv else None
            if isinstance(node.op, ast.FloorDiv):
                return (lv or 0) // rv if rv else None
            if isinstance(node.op, ast.Mod):
                return (lv or 0) % rv if rv else None
            if isinstance(node.op, ast.Pow):
                return (lv or 0) ** (rv or 0)
        if isinstance(node, ast.BoolOp):
            if isinstance(node.op, ast.And):
                return all(bool(_ev(v)) for v in node.values)
            if isinstance(node.op, ast.Or):
                return any(bool(_ev(v)) for v in node.values)
        if isinstance(node, ast.Compare):
            left = _ev(node.left)
            for op, comp in zip(node.ops, node.comparators):
                right = _ev(comp)
                if isinstance(op, ast.Eq):
                    ok = left == right
                elif isinstance(op, ast.NotEq):
                    ok = left != right
                elif isinstance(op, ast.Lt):
                    ok = left is not None and right is not None and left < right
                elif isinstance(op, ast.LtE):
                    ok = left is not None and right is not None and left <= right
                elif isinstance(op, ast.Gt):
                    ok = left is not None and right is not None and left > right
                elif isinstance(op, ast.GtE):
                    ok = left is not None and right is not None and left >= right
                else:
                    raise ValueError(f"Unsupported comparison operator: {type(op).__name__}")
                if not ok:
                    return False
                left = right
            return True
        if isinstance(node, ast.IfExp):
            return _ev(node.body) if _ev(node.test) else _ev(node.orelse)
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name):
            fn = funcs.get(node.func.id.lower())
            if fn is None:
                raise ValueError(f"Function not permitted in M expression: {node.func.id}")
            return fn(*[_ev(a) for a in node.args])
        raise ValueError(f"Disallowed M expression node: {type(node).__name__}")

    return _ev(tree)


# ---------------------------------------------------------------------------
# Transformation Steps
# ---------------------------------------------------------------------------


def _coerce_value(val: Any, typ: str) -> Any:
    if val is None or (isinstance(val, str) and val.strip() == ""):
        return None
    t = typ.strip().lower()
    if t.startswith("type nullable "):
        t = t[len("type nullable ") :].strip()
    elif t.startswith("type "):
        t = t[len("type ") :].strip()
    if t.endswith(".type"):
        t = t[:-5].strip()
    if t in ("any", "null"):
        return val
    if t in ("int", "int64", "integer"):
        if isinstance(val, bool):
            return int(val)
        return int(float(str(val).replace(",", "")))
    if t in ("float", "number", "double", "decimal", "currency", "single"):
        return float(str(val).replace(",", ""))
    if t in ("text", "string", "str"):
        if isinstance(val, dt.datetime):
            return val.isoformat(sep="T", timespec="seconds")
        if isinstance(val, dt.date):
            return val.isoformat()
        if isinstance(val, bool):
            return "true" if val else "false"
        return str(val)
    if t in ("bool", "boolean", "logical"):
        if isinstance(val, bool):
            return val
        s = str(val).strip().lower()
        if s in ("true", "1", "yes"):
            return True
        if s in ("false", "0", "no"):
            return False
        raise ValueError(f"Cannot coerce {val!r} to bool")
    if t == "date":
        if isinstance(val, dt.datetime):
            return val.date().isoformat()
        if isinstance(val, dt.date):
            return val.isoformat()
        s = str(val).strip()
        try:
            return dt.date.fromisoformat(s[:10]).isoformat()
        except ValueError:
            for fmt in ("%m/%d/%Y", "%d/%m/%Y", "%Y/%m/%d"):
                try:
                    return dt.datetime.strptime(s[:10], fmt).date().isoformat()
                except ValueError:
                    continue
            raise
    if t in ("datetime", "datetimezone"):
        if isinstance(val, dt.datetime):
            return val.isoformat(sep="T", timespec="seconds")
        if isinstance(val, dt.date):
            return dt.datetime(val.year, val.month, val.day).isoformat(sep="T", timespec="seconds")
        s = str(val).strip().replace("Z", "")
        try:
            return dt.datetime.fromisoformat(s).isoformat(sep="T", timespec="seconds")
        except ValueError:
            return f"{_coerce_value(s, 'date')}T00:00:00"
    raise ValueError(f"Unsupported ChangeType target: {typ!r}")


def _sort_key(val: Any, *, ascending: bool) -> tuple[Any, ...]:
    if val is None or val == "":
        return (1, 0, "")
    if isinstance(val, bool):
        k = (0, 2, int(val))
    elif isinstance(val, (int, float)):
        k = (0, 0, float(val))
    else:
        k = (0, 1, str(val).lower())
    if ascending:
        return k
    # Invert values when descending while still keeping None/blanks last
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return (0, 0, -float(val))
    if isinstance(val, bool):
        return (0, 2, -int(val))
    inv_str = "".join(chr(0x10FFFF - ord(ch)) for ch in str(val).lower())
    return (0, 1, inv_str)


def _compare_filter(cell: Any, op: str, target: Any) -> bool:
    o = op.strip().lower()
    if o == "isnull":
        return cell is None or cell == ""
    if o == "notnull":
        return cell is not None and cell != ""
    if o in ("contains", "not_contains", "startswith", "endswith"):
        s = "" if cell is None else str(cell).lower()
        t = "" if target is None else str(target).lower()
        if o == "contains":
            return t in s
        if o == "not_contains":
            return t not in s
        if o == "startswith":
            return s.startswith(t)
        return s.endswith(t)
    # Numeric fallback when comparing numbers with numeric strings
    lv, rv = cell, target
    if isinstance(lv, (int, float)) and isinstance(rv, str):
        try:
            rv = float(rv)
        except ValueError:
            pass
    elif isinstance(lv, str) and isinstance(rv, (int, float)):
        try:
            lv = float(lv)
        except ValueError:
            pass
    if o == "eq":
        return lv == rv
    if o == "ne":
        return lv != rv
    if lv is None or rv is None:
        return False
    if o == "gt":
        return lv > rv
    if o == "ge":
        return lv >= rv
    if o == "lt":
        return lv < rv
    if o == "le":
        return lv <= rv
    raise ValueError(f"Unsupported FilterRows op: {op!r}")


def apply_step(
    table: TabularData,
    step: QueryStep,
    *,
    resolve_query: Any = None,
    cancel_event: threading.Event | None = None,
) -> TabularData:
    """Apply a single Power Query transformation step to ``table``."""
    _check_cancelled(cancel_event)
    op = step.op
    p = step.params

    if op == "PromoteHeaders":
        if not table.rows:
            return table.copy()
        cols = _dedupe_headers(table.rows[0])
        return TabularData(columns=cols, rows=[list(r) for r in table.rows[1:]])

    if op == "SelectColumns":
        cols = list(p.get("columns", []))
        idxs = [table.col_index(c) for c in cols]
        return TabularData(
            columns=[table.columns[i] for i in idxs],
            rows=[[r[i] for i in idxs] for r in table.rows],
        )

    if op == "RemoveColumns":
        drop = {table.col_index(c) for c in p.get("columns", [])}
        keep = [i for i in range(len(table.columns)) if i not in drop]
        return TabularData(
            columns=[table.columns[i] for i in keep],
            rows=[[r[i] for i in keep] for r in table.rows],
        )

    if op == "FilterRows":
        m_expr = p.get("m_expr")
        if m_expr:
            from hms_excel.data_tools.m_lang import eval_m_row_expr

            out_rows = []
            for r in table.rows:
                _check_cancelled(cancel_event)
                if eval_m_row_expr(str(m_expr), dict(zip(table.columns, r))) is True:
                    out_rows.append(list(r))
            return TabularData(columns=list(table.columns), rows=out_rows)
        ci = table.col_index(str(p["column"]))
        fop = str(p.get("op", "eq"))
        val = p.get("value")
        return TabularData(
            columns=list(table.columns),
            rows=[list(r) for r in table.rows if _compare_filter(r[ci], fop, val)],
        )

    if op == "SortRows":
        specs = list(p.get("specs", []))
        out = [list(r) for r in table.rows]
        for spec in reversed(specs):
            col_name, asc = spec[0], bool(spec[1]) if len(spec) > 1 else True
            ci = table.col_index(str(col_name))
            out.sort(key=lambda r: _sort_key(r[ci], ascending=asc))
        return TabularData(columns=list(table.columns), rows=out)

    if op == "ChangeType":
        col_types: dict[str, str] = dict(p.get("col_types", {}))
        resolved = {table.col_index(k): str(v) for k, v in col_types.items()}
        out_rows = []
        for r in table.rows:
            nr = list(r)
            for ci, typ in resolved.items():
                nr[ci] = _coerce_value(nr[ci], typ)
            out_rows.append(nr)
        return TabularData(columns=list(table.columns), rows=out_rows)

    if op == "SplitColumn":
        ci = table.col_index(str(p["column"]))
        delim = str(p.get("delimiter", ","))
        parts_list: list[list[Any]] = []
        max_parts = 1
        for r in table.rows:
            raw = "" if r[ci] is None else str(r[ci])
            split_v = [_auto_parse_scalar(x.strip()) for x in raw.split(delim)]
            max_parts = max(max_parts, len(split_v))
            parts_list.append(split_v)
        explicit_names = list(p.get("new_columns") or [])
        base = table.columns[ci]
        new_names = [
            explicit_names[i] if i < len(explicit_names) else f"{base}.{i + 1}"
            for i in range(max_parts)
        ]
        cols = _dedupe_headers(table.columns[:ci] + new_names + table.columns[ci + 1 :])
        rows = []
        for r, sp in zip(table.rows, parts_list):
            padded = sp + [None] * (max_parts - len(sp))
            rows.append(r[:ci] + padded + r[ci + 1 :])
        return TabularData(columns=cols, rows=rows)

    if op == "MergeColumns":
        src_cols = list(p.get("columns", []))
        sep = str(p.get("separator", " "))
        new_name = str(p.get("new_name", "Merged"))
        idxs = [table.col_index(c) for c in src_cols]
        drop = set(idxs)
        insert_at = min(idxs) if idxs else len(table.columns)
        new_cols = []
        inserted = False
        for i, c in enumerate(table.columns):
            if i == insert_at and not inserted:
                new_cols.append(new_name)
                inserted = True
            if i not in drop:
                new_cols.append(c)
        if not inserted:
            new_cols.append(new_name)
        new_cols = _dedupe_headers(new_cols)
        out_rows = []
        for r in table.rows:
            merged_val = sep.join("" if r[i] is None else str(r[i]) for i in idxs)
            nr = []
            did = False
            for i, val in enumerate(r):
                if i == insert_at and not did:
                    nr.append(merged_val)
                    did = True
                if i not in drop:
                    nr.append(val)
            if not did:
                nr.append(merged_val)
            out_rows.append(nr)
        return TabularData(columns=new_cols, rows=out_rows)

    if op == "AddCalculatedColumn":
        new_col = str(p["name"])
        expr = str(p["expression"])
        cols = _dedupe_headers(table.columns + [new_col])
        out_rows = []
        for r in table.rows:
            rmap = dict(zip(table.columns, r))
            val = _eval_calculated_expr(expr, rmap)
            out_rows.append(list(r) + [val])
        return TabularData(columns=cols, rows=out_rows)

    if op == "GroupBy":
        keys = list(p.get("keys", []))
        aggs = list(p.get("aggregations", []))
        key_idxs = [table.col_index(k) for k in keys]
        buckets: dict[tuple[Any, ...], list[list[Any]]] = {}
        for r in table.rows:
            kt = tuple(r[i] for i in key_idxs)
            buckets.setdefault(kt, []).append(r)
        out_cols = list(keys) + [str(a["name"]) for a in aggs]
        out_rows: list[list[Any]] = []
        for kt, group_rows in buckets.items():
            row_out = list(kt)
            for agg in aggs:
                m_agg = agg.get("m_agg")
                if m_agg:
                    from hms_excel.data_tools.m_lang import eval_m_callable

                    sub_tbl = TabularData(columns=list(table.columns), rows=[list(gr) for gr in group_rows])
                    val = eval_m_callable(str(m_agg), sub_tbl, cancel_event=cancel_event)
                    if agg.get("type"):
                        val = _coerce_value(val, str(agg["type"]))
                    row_out.append(val)
                    continue
                aop = str(agg.get("op", "sum")).lower()
                if aop == "count_rows":
                    row_out.append(len(group_rows))
                    continue
                ci = table.col_index(str(agg["column"]))
                vals = [gr[ci] for gr in group_rows if gr[ci] is not None and gr[ci] != ""]
                if aop == "count":
                    row_out.append(len(vals))
                elif aop in ("sum", "avg", "average"):
                    nums = [float(v) for v in vals]
                    if aop == "sum":
                        row_out.append(sum(nums))
                    else:
                        row_out.append(sum(nums) / len(nums) if nums else None)
                elif aop == "min":
                    row_out.append(min(vals) if vals else None)
                elif aop == "max":
                    row_out.append(max(vals) if vals else None)
                else:
                    raise ValueError(f"Unsupported GroupBy agg op: {aop!r}")
            out_rows.append(row_out)
        return TabularData(columns=_dedupe_headers(out_cols), rows=out_rows)

    if op == "UnpivotColumns":
        from hms_excel.data_tools import m_lang as _ml

        attr_col = str(p.get("attribute_col", "Attribute"))
        val_col = str(p.get("value_col", "Value"))
        mode = str(p.get("mode", "other")).lower()
        ev_u = _ml._MEvaluator(cancel_event=cancel_event)
        if mode == "selected":
            sel_cols = list(p.get("columns", p.get("unpivot_columns", [])))
            return ev_u._tbl_unpivot(table, sel_cols, attr_col, val_col, other=False)
        return ev_u._tbl_unpivot(table, list(p.get("id_columns", [])), attr_col, val_col, other=True)

    if op == "MergeJoin":
        if resolve_query is None:
            raise ValueError("MergeJoin requires query resolver context")
        right_name = str(p["right_query"])
        right_tbl: TabularData = resolve_query(right_name)
        l_keys_raw = p.get("left_keys") or [p["left_key"]]
        r_keys_raw = p.get("right_keys") or [p["right_key"]]
        l_idxs = [table.col_index(str(k)) for k in l_keys_raw]
        r_idxs = [right_tbl.col_index(str(k)) for k in r_keys_raw]
        kind = str(p.get("join_kind", "left")).lower()
        prefix = str(p.get("prefix", f"{right_name}."))
        sel_r_names = list(p["right_columns"]) if p.get("right_columns") is not None else list(right_tbl.columns)
        sel_r_idxs = [right_tbl.col_index(str(c)) for c in sel_r_names]
        right_cols = [f"{prefix}{c}" if c in table.columns else c for c in sel_r_names]
        out_cols = _dedupe_headers(table.columns + right_cols)

        right_index: dict[tuple[Any, ...], list[tuple[int, list[Any]]]] = {}
        for ri, rr in enumerate(right_tbl.rows):
            kt = tuple(rr[i] for i in r_idxs)
            right_index.setdefault(kt, []).append((ri, [rr[i] for i in sel_r_idxs]))

        matched_right: set[int] = set()
        out_rows = []
        empty_left = [None] * len(table.columns)
        empty_right = [None] * len(sel_r_idxs)

        for lr in table.rows:
            kt = tuple(lr[i] for i in l_idxs)
            matches = right_index.get(kt, [])
            if matches:
                for ri, rr in matches:
                    matched_right.add(ri)
                    if kind in ("left", "left_outer", "right", "right_outer", "full", "full_outer", "inner"):
                        out_rows.append(list(lr) + list(rr))
            elif kind in ("left", "left_outer", "full", "full_outer", "left_anti"):
                out_rows.append(list(lr) + list(empty_right))

        if kind in ("right", "right_outer", "full", "full_outer", "right_anti"):
            for ri, rr in enumerate(right_tbl.rows):
                if ri not in matched_right:
                    out_rows.append(list(empty_left) + [rr[i] for i in sel_r_idxs])

        return TabularData(columns=out_cols, rows=out_rows)

    if op == "AppendQueries":
        if resolve_query is None:
            raise ValueError("AppendQueries requires query resolver context")
        others = [resolve_query(str(qn)) for qn in p.get("queries", [])]
        all_tables = [table] + others
        merged_cols: list[str] = []
        seen: set[str] = set()
        for t in all_tables:
            for c in t.columns:
                if c not in seen:
                    seen.add(c)
                    merged_cols.append(c)
        out_rows = []
        for t in all_tables:
            pos_map = {c: idx for idx, c in enumerate(t.columns)}
            for r in t.rows:
                out_rows.append([r[pos_map[c]] if c in pos_map else None for c in merged_cols])
        return TabularData(columns=merged_cols, rows=out_rows)

    if op == "ConditionalColumn":
        new_col = str(p["name"])
        clauses = list(p.get("clauses", []))
        otherwise_val = p.get("else_value", None)
        otherwise_is_col = bool(p.get("else_is_column", False))
        cols = _dedupe_headers(table.columns + [new_col])
        out_rows = []
        for r in table.rows:
            _check_cancelled(cancel_event)
            res_val: Any = None
            matched = False
            for cl in clauses:
                ci = table.col_index(str(cl["column"]))
                cl_op = str(cl.get("op", "eq"))
                target_val = cl.get("value")
                if cl.get("value_is_column") and target_val is not None:
                    target_val = r[table.col_index(str(target_val))]
                if _compare_filter(r[ci], cl_op, target_val):
                    out_v = cl.get("output")
                    if cl.get("output_is_column") and out_v is not None:
                        res_val = r[table.col_index(str(out_v))]
                    else:
                        res_val = out_v
                    matched = True
                    break
            if not matched:
                if otherwise_is_col and otherwise_val is not None:
                    res_val = r[table.col_index(str(otherwise_val))]
                else:
                    res_val = otherwise_val
            out_rows.append(list(r) + [res_val])
        return TabularData(columns=cols, rows=out_rows)

    # Phase 14C real Power Query M step operations (reusing m_lang helpers)
    from hms_excel.data_tools import m_lang as _ml

    ev = _ml._MEvaluator(resolve_query=resolve_query, cancel_event=cancel_event)
    if op == "DemoteHeaders":
        return ev._tbl_demote_headers(table)
    if op in ("FillDown", "FillUp"):
        return ev._tbl_fill(table, list(p.get("columns", [])), down=(op == "FillDown"))
    if op == "ReplaceValue":
        replacer_key = "Replacer.ReplaceValue" if p.get("match_entire") else "Replacer.ReplaceText"
        return ev._tbl_replace_value(
            table,
            p.get("old_value"),
            p.get("new_value"),
            ev.builtins[replacer_key],
            list(p.get("columns", [])),
        )
    if op == "PivotColumns":
        attr_col = str(p["attribute_col"])
        val_col = str(p["value_col"])
        ai = table.col_index(attr_col)
        piv_vals = list(p.get("pivot_values") or ev.builtins["List.Distinct"]([r[ai] for r in table.rows if r[ai] is not None]))
        agg_key = str(p.get("agg", "sum")).lower()
        agg_map = {
            "sum": ev.builtins["List.Sum"],
            "avg": ev.builtins["List.Average"],
            "average": ev.builtins["List.Average"],
            "count": ev.builtins["List.Count"],
            "min": ev.builtins["List.Min"],
            "max": ev.builtins["List.Max"],
            "none": None,
            "first": None,
        }
        if agg_key not in agg_map:
            raise ValueError(f"Unsupported PivotColumns aggregation: {agg_key!r}")
        return ev._tbl_pivot(table, piv_vals, attr_col, val_col, agg_map[agg_key])
    if op == "RenameColumns":
        return ev._tbl_rename_columns(table, list(p.get("renames", [])))
    if op == "DistinctRows":
        cols = p.get("columns")
        return ev._tbl_distinct(table, cols if cols else None)
    if op == "TransformColumns":
        fn_map = {
            "upper": ev.builtins["Text.Upper"],
            "lower": ev.builtins["Text.Lower"],
            "proper": ev.builtins["Text.Proper"],
            "trim": ev.builtins["Text.Trim"],
            "clean": ev.builtins["Text.Clean"],
        }
        ops_list: list[Any] = []
        for tspec in p.get("transforms", []):
            col = str(tspec["column"])
            m_fn = tspec.get("m_fn")
            if m_fn:
                fn_obj = ev.eval_node(_ml.parse_m_ast(str(m_fn)), {}, depth=0)
            else:
                op_k = str(tspec.get("op", "trim")).lower()
                if op_k not in fn_map:
                    raise ValueError(f"Unsupported TransformColumns op: {op_k!r}")
                fn_obj = fn_map[op_k]
            ctype = _ml.MTypeRef(str(tspec["type"])) if tspec.get("type") else None
            ops_list.append([col, fn_obj, ctype] if ctype is not None else [col, fn_obj])
        return ev._tbl_transform_columns(table, ops_list)
    if op == "FirstN":
        cnt = max(0, int(p.get("count", 10)))
        return TabularData(columns=list(table.columns), rows=[list(r) for r in table.rows[:cnt]])
    if op == "SkipRows":
        cnt = max(0, int(p.get("count", 0)))
        return TabularData(columns=list(table.columns), rows=[list(r) for r in table.rows[cnt:]])
    if op == "ReorderColumns":
        return ev._tbl_reorder_columns(table, list(p.get("columns", [])))
    if op == "NestedJoin":
        if resolve_query is None:
            raise ValueError("NestedJoin requires query resolver context")
        right_name = str(p["right_query"])
        right_tbl = resolve_query(right_name)
        lkeys = p.get("left_keys") or p["left_key"]
        rkeys = p.get("right_keys") or p["right_key"]
        new_col = str(p.get("new_column", right_name))
        jk_map = {"inner": 0, "left": 1, "left_outer": 1, "leftouter": 1, "right": 2, "right_outer": 2, "rightouter": 2, "full": 3, "full_outer": 3, "fullouter": 3, "left_anti": 4, "leftanti": 4, "right_anti": 5, "rightanti": 5}
        jk = jk_map.get(str(p.get("join_kind", "left")).lower(), 1)
        return ev._tbl_nested_join(table, lkeys, right_tbl, rkeys, new_col, jk)
    if op == "ExpandTableColumn":
        return ev._tbl_expand_table_column(
            table,
            str(p["column"]),
            list(p.get("columns", [])),
            p.get("new_columns"),
        )
    if op == "MStep":
        prev_name = str(p.get("prev_var", "_prev"))
        res = _ml.eval_m_step_expr(
            str(p["expr"]),
            {prev_name: table, "_prev": table},
            resolve_query=resolve_query,
            cancel_event=cancel_event,
        )
        if isinstance(res, TabularData):
            return res
        raise ValueError(f"M step did not evaluate to a table: {op!r}")

    raise ValueError(f"Unsupported Power Query step operation: {op!r}")


# ---------------------------------------------------------------------------
# Power Query M Script Renderer & Real M Parser
# ---------------------------------------------------------------------------

_EXCEL_NATIVE_STEP_OPS = frozenset(
    {
        "DemoteHeaders",
        "FillDown",
        "FillUp",
        "ReplaceValue",
        "PivotColumns",
        "RenameColumns",
        "DistinctRows",
        "TransformColumns",
        "FirstN",
        "SkipRows",
        "ReorderColumns",
        "NestedJoin",
        "ExpandTableColumn",
        "MStep",
    }
)

_M_TYPE_TO_EXCEL = {
    "int": "Int64.Type",
    "int64": "Int64.Type",
    "integer": "Int64.Type",
    "float": "type number",
    "number": "type number",
    "double": "type number",
    "decimal": "type number",
    "text": "type text",
    "string": "type text",
    "str": "type text",
    "bool": "type logical",
    "boolean": "type logical",
    "logical": "type logical",
    "date": "type date",
    "datetime": "type datetime",
}


def _m_join_kind_ident(kind: str) -> str:
    return {
        "left": "JoinKind.LeftOuter",
        "left_outer": "JoinKind.LeftOuter",
        "right": "JoinKind.RightOuter",
        "right_outer": "JoinKind.RightOuter",
        "full": "JoinKind.FullOuter",
        "full_outer": "JoinKind.FullOuter",
        "inner": "JoinKind.Inner",
        "left_anti": "JoinKind.LeftAnti",
        "right_anti": "JoinKind.RightAnti",
    }.get(kind.strip().lower(), "JoinKind.LeftOuter")


def _m_filter_predicate(p: dict[str, Any], ml: Any) -> str:
    if p.get("m_expr"):
        return str(p["m_expr"])
    col = str(p["column"])
    fop = str(p.get("op", "eq")).strip().lower()
    val = p.get("value")
    lit = ml.python_to_m_literal(val)
    if fop == "isnull":
        return f'[{col}] = null or [{col}] = ""'
    if fop == "notnull":
        return f'[{col}] <> null and [{col}] <> ""'
    if fop == "contains":
        return f"Text.Contains(Text.From([{col}]), {ml.python_to_m_literal('' if val is None else str(val))}, Comparer.OrdinalIgnoreCase)"
    if fop == "not_contains":
        return f"not Text.Contains(Text.From([{col}]), {ml.python_to_m_literal('' if val is None else str(val))}, Comparer.OrdinalIgnoreCase)"
    if fop == "startswith":
        return f"Text.StartsWith(Text.From([{col}]), {ml.python_to_m_literal('' if val is None else str(val))}, Comparer.OrdinalIgnoreCase)"
    if fop == "endswith":
        return f"Text.EndsWith(Text.From([{col}]), {ml.python_to_m_literal('' if val is None else str(val))}, Comparer.OrdinalIgnoreCase)"
    op_sym = {"eq": "=", "ne": "<>", "gt": ">", "ge": ">=", "lt": "<", "le": "<="}.get(fop, "=")
    return f"[{col}] {op_sym} {lit}"


def _render_step_as_excel_m(ident: str, prev: str, step: QueryStep) -> list[str]:
    from hms_excel.data_tools import m_lang as ml

    op = step.op
    p = step.params
    lit = ml.python_to_m_literal
    if op == "PromoteHeaders":
        return [f"    {ident} = Table.PromoteHeaders({prev}, [PromoteAllScalars=true])"]
    if op == "DemoteHeaders":
        return [f"    {ident} = Table.DemoteHeaders({prev})"]
    if op == "SelectColumns":
        return [f"    {ident} = Table.SelectColumns({prev}, {lit(list(p.get('columns', [])))})"]
    if op == "RemoveColumns":
        return [f"    {ident} = Table.RemoveColumns({prev}, {lit(list(p.get('columns', [])))})"]
    if op == "ReorderColumns":
        return [f"    {ident} = Table.ReorderColumns({prev}, {lit(list(p.get('columns', [])))})"]
    if op == "RenameColumns":
        return [f"    {ident} = Table.RenameColumns({prev}, {lit([list(x) for x in p.get('renames', [])])})"]
    if op == "DistinctRows":
        cols = list(p.get("columns") or [])
        if cols:
            return [f"    {ident} = Table.Distinct({prev}, {lit(cols)})"]
        return [f"    {ident} = Table.Distinct({prev})"]
    if op == "FirstN":
        return [f"    {ident} = Table.FirstN({prev}, {int(p.get('count', 10))})"]
    if op == "SkipRows":
        return [f"    {ident} = Table.Skip({prev}, {int(p.get('count', 0))})"]
    if op == "FillDown":
        return [f"    {ident} = Table.FillDown({prev}, {lit(list(p.get('columns', [])))})"]
    if op == "FillUp":
        return [f"    {ident} = Table.FillUp({prev}, {lit(list(p.get('columns', [])))})"]
    if op == "ReplaceValue":
        rep_fn = "Replacer.ReplaceValue" if p.get("match_entire") else "Replacer.ReplaceText"
        return [
            f"    {ident} = Table.ReplaceValue({prev}, {lit(p.get('old_value'))}, {lit(p.get('new_value'))}, {rep_fn}, {lit(list(p.get('columns', [])))})"
        ]
    if op == "PivotColumns":
        attr_col = str(p["attribute_col"])
        val_col = str(p["value_col"])
        piv_vals = p.get("pivot_values")
        pv_expr = lit(list(piv_vals)) if piv_vals else f"List.Distinct({prev}[{attr_col}])"
        agg = str(p.get("agg", "sum")).lower()
        agg_fn = {"sum": "List.Sum", "avg": "List.Average", "average": "List.Average", "count": "List.Count", "min": "List.Min", "max": "List.Max"}.get(agg)
        extra = f", {agg_fn}" if agg_fn else ""
        return [f"    {ident} = Table.Pivot({prev}, {pv_expr}, {lit(attr_col)}, {lit(val_col)}{extra})"]
    if op == "UnpivotColumns":
        attr_col = lit(str(p.get("attribute_col", "Attribute")))
        val_col = lit(str(p.get("value_col", "Value")))
        if str(p.get("mode", "other")).lower() == "selected":
            cols = list(p.get("columns", p.get("unpivot_columns", [])))
            return [f"    {ident} = Table.Unpivot({prev}, {lit(cols)}, {attr_col}, {val_col})"]
        return [f"    {ident} = Table.UnpivotOtherColumns({prev}, {lit(list(p.get('id_columns', [])))}, {attr_col}, {val_col})"]
    if op == "ChangeType":
        pairs = []
        for k, v in dict(p.get("col_types", {})).items():
            m_typ = _M_TYPE_TO_EXCEL.get(str(v).strip().lower(), "type text")
            pairs.append(f"{{{lit(str(k))}, {m_typ}}}")
        return [f"    {ident} = Table.TransformColumnTypes({prev}, {{{', '.join(pairs)}}})"]
    if op == "TransformColumns":
        fn_ident_map = {"upper": "Text.Upper", "lower": "Text.Lower", "proper": "Text.Proper", "trim": "Text.Trim", "clean": "Text.Clean"}
        items = []
        for ts in list(p.get("transforms", [])):
            col = lit(str(ts["column"]))
            fn_txt = str(ts.get("m_fn") or fn_ident_map.get(str(ts.get("op", "trim")).lower(), "Text.Trim"))
            typ_txt = _M_TYPE_TO_EXCEL.get(str(ts.get("type", "")).lower())
            items.append(f"{{{col}, {fn_txt}, {typ_txt}}}" if typ_txt else f"{{{col}, {fn_txt}}}")
        return [f"    {ident} = Table.TransformColumns({prev}, {{{', '.join(items)}}})"]
    if op == "FilterRows":
        return [f"    {ident} = Table.SelectRows({prev}, each {_m_filter_predicate(p, ml)})"]
    if op == "SortRows":
        specs = []
        for sp in list(p.get("specs", [])):
            asc = bool(sp[1]) if len(sp) > 1 else True
            specs.append(f"{{{lit(str(sp[0]))}, {'Order.Ascending' if asc else 'Order.Descending'}}}")
        return [f"    {ident} = Table.Sort({prev}, {{{', '.join(specs)}}})"]
    if op == "SplitColumn":
        delim = lit(str(p.get("delimiter", ",")))
        new_cols = p.get("new_columns")
        extra = f", {lit(list(new_cols))}" if new_cols else ""
        return [f"    {ident} = Table.SplitColumn({prev}, {lit(str(p['column']))}, Splitter.SplitTextByDelimiter({delim}, QuoteStyle.Csv){extra})"]
    if op == "MergeColumns":
        sep = lit(str(p.get("separator", " ")))
        return [f"    {ident} = Table.CombineColumns({prev}, {lit(list(p.get('columns', [])))}, Combiner.CombineTextByDelimiter({sep}, QuoteStyle.None), {lit(str(p.get('new_name', 'Merged')))})"]
    if op == "AddCalculatedColumn":
        return [f"    {ident} = Table.AddColumn({prev}, {lit(str(p['name']))}, each {p['expression']})"]
    if op == "ConditionalColumn":
        clauses = list(p.get("clauses", []))
        else_v = p.get("else_value")
        tail = f"[{else_v}]" if p.get("else_is_column") and else_v is not None else lit(else_v)
        for cl in reversed(clauses):
            c_pred = _m_filter_predicate(
                {
                    "column": cl["column"],
                    "op": cl.get("op", "eq"),
                    "value": cl.get("value"),
                },
                ml,
            )
            if cl.get("value_is_column") and cl.get("value") is not None:
                op_sym = {"eq": "=", "ne": "<>", "gt": ">", "ge": ">=", "lt": "<", "le": "<="}.get(str(cl.get("op", "eq")).lower(), "=")
                c_pred = f"[{cl['column']}] {op_sym} [{cl['value']}]"
            out_txt = f"[{cl['output']}]" if cl.get("output_is_column") and cl.get("output") is not None else lit(cl.get("output"))
            tail = f"if {c_pred} then {out_txt} else {tail}"
        return [f"    {ident} = Table.AddColumn({prev}, {lit(str(p['name']))}, each {tail})"]
    if op == "GroupBy":
        keys = lit(list(p.get("keys", [])))
        agg_strs = []
        for agg in list(p.get("aggregations", [])):
            aname = lit(str(agg["name"]))
            if agg.get("m_agg"):
                agg_strs.append(f"{{{aname}, {agg['m_agg']}}}")
                continue
            aop = str(agg.get("op", "sum")).lower()
            if aop == "count_rows":
                agg_strs.append(f"{{{aname}, each Table.RowCount(_), Int64.Type}}")
            else:
                col = str(agg["column"])
                fn = {"sum": "List.Sum", "avg": "List.Average", "average": "List.Average", "count": "List.NonNullCount", "min": "List.Min", "max": "List.Max"}.get(aop, "List.Sum")
                t_sfx = ", type number" if aop in ("sum", "avg", "average") else (", Int64.Type" if aop == "count" else "")
                agg_strs.append(f"{{{aname}, each {fn}([{col}]){t_sfx}}}")
        return [f"    {ident} = Table.Group({prev}, {keys}, {{{', '.join(agg_strs)}}})"]
    if op == "NestedJoin":
        lkeys = lit(p.get("left_keys") or [p["left_key"]])
        rkeys = lit(p.get("right_keys") or [p["right_key"]])
        rq = ml.format_m_ident(str(p["right_query"]))
        nc = lit(str(p.get("new_column", p["right_query"])))
        jk = _m_join_kind_ident(str(p.get("join_kind", "left")))
        return [f"    {ident} = Table.NestedJoin({prev}, {lkeys}, {rq}, {rkeys}, {nc}, {jk})"]
    if op == "ExpandTableColumn":
        nc = p.get("new_columns")
        extra = f", {lit(list(nc))}" if nc else ""
        return [f"    {ident} = Table.ExpandTableColumn({prev}, {lit(str(p['column']))}, {lit(list(p.get('columns', [])))}{extra})"]
    if op == "MergeJoin":
        rq_name = str(p["right_query"])
        rq = ml.format_m_ident(rq_name)
        lkeys = lit(p.get("left_keys") or [p["left_key"]])
        rkeys = lit(p.get("right_keys") or [p["right_key"]])
        jk = _m_join_kind_ident(str(p.get("join_kind", "left")))
        raw_j = ident.removeprefix('#"').removesuffix('"')
        tmp_ident = ml.format_m_ident(f"Nested_{raw_j}")
        prefix = str(p.get("prefix", f"{rq_name}."))
        rcols = list(p.get("right_columns") or [])
        exp_cols = lit(rcols) if rcols else lit([str(p.get("right_key", ""))])
        new_cols = lit([f"{prefix}{c}" for c in rcols]) if rcols else lit([f"{prefix}{p.get('right_key', '')}"])
        return [
            f"    {tmp_ident} = Table.NestedJoin({prev}, {lkeys}, {rq}, {rkeys}, {lit(raw_j)}, {jk})",
            f"    {ident} = Table.ExpandTableColumn({tmp_ident}, {lit(raw_j)}, {exp_cols}, {new_cols})",
        ]
    if op == "AppendQueries":
        q_idents = [prev] + [ml.format_m_ident(str(qn)) for qn in list(p.get("queries", []))]
        return [f"    {ident} = Table.Combine({{{', '.join(q_idents)}}})"]
    if op == "MStep":
        return [f"    {ident} = {p['expr']}"]
    payload = json.dumps(step.params, ensure_ascii=False)
    return [f"    {ident} = Table.{op}({prev}, {payload})"]


def render_m_script(q: PowerQueryDefinition, *, excel_style: bool = False) -> str:
    """Render an editable Power Query Formula Language (M) ``let ... in ...`` script."""
    if q.source_kind.lower() == "m_script" and not q.steps and q.m_code.strip():
        return q.m_code

    lines: list[str] = []
    sp = q.source_params
    extra_keys = {
        "csv": {"path"},
        "json": {"path"},
        "html": {"path"},
        "sqlite": {"db_path", "sql"},
        "folder": {"dir_path"},
        "combine_folder": {"dir_path", "glob_pattern"},
        "excel_workbook": {"path"},
        "web": {"url"},
        "rest_api": {"url"},
        "odbc": {"connection_string", "sql"},
        "range": {"ref"},
    }.get(q.source_kind, set())
    meta_sp = {
        k: v
        for k, v in sp.items()
        if k not in extra_keys and k not in _SECRET_SOURCE_KEYS and v not in (None, "")
    }
    if meta_sp:
        lines.append(f"// hms:source_params {json.dumps(meta_sp, ensure_ascii=False)}")
    lines.append("let")
    prev = "Source"
    if q.source_kind == "csv":
        path_lit = str(sp.get("path", "")).replace('"', '""')
        lines.append(f'    Source = Csv.Document(File.Contents("{path_lit}"))')
    elif q.source_kind == "json":
        path_lit = str(sp.get("path", "")).replace('"', '""')
        lines.append(f'    Source = Json.Document(File.Contents("{path_lit}"))')
    elif q.source_kind == "html":
        path_lit = str(sp.get("path", "")).replace('"', '""')
        lines.append(f'    Source = Web.Page(File.Contents("{path_lit}"))')
    elif q.source_kind == "sqlite":
        db_lit = str(sp.get("db_path", "")).replace('"', '""')
        sql_lit = str(sp.get("sql", "")).replace('"', '""')
        lines.append(f'    Source = Sqlite.Query("{db_lit}", "{sql_lit}")')
    elif q.source_kind == "folder":
        dir_lit = str(sp.get("dir_path", "")).replace('"', '""')
        lines.append(f'    Source = Folder.Files("{dir_lit}")')
    elif q.source_kind == "combine_folder":
        dir_lit = str(sp.get("dir_path", "")).replace('"', '""')
        glob_lit = str(sp.get("glob_pattern", "*")).replace('"', '""')
        lines.append(f'    Source = Folder.Combine("{dir_lit}", "{glob_lit}")')
    elif q.source_kind == "excel_workbook":
        path_lit = str(sp.get("path", "")).replace('"', '""')
        lines.append(f'    Source = Excel.Workbook(File.Contents("{path_lit}"), null, true)')
    elif q.source_kind == "web":
        url_lit = str(sp.get("url", "")).replace('"', '""')
        lines.append(f'    Source = Web.Contents("{url_lit}")')
    elif q.source_kind == "rest_api":
        url_lit = str(sp.get("url", "")).replace('"', '""')
        lines.append(f'    Source = Rest.Contents("{url_lit}")')
    elif q.source_kind == "odbc":
        conn_lit = str(sp.get("connection_string") or f"DSN={sp.get('dsn', '')};").replace('"', '""')
        sql_lit = str(sp.get("sql", "")).replace('"', '""')
        lines.append(f'    Source = Odbc.Query("{conn_lit}", "{sql_lit}")')
    else:
        ref_lit = str(sp.get("ref", "Sheet1!A1")).replace('"', '""')
        lines.append(f'    Source = Excel.CurrentWorkbook(){{[Name="{ref_lit}"]}}[Content]')

    for idx, step in enumerate(q.steps, start=1):
        sname = step.name or f"{step.op}_{idx}"
        ident = sname if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", sname) else '#"' + sname.replace('"', '""') + '"'
        if excel_style or step.op in _EXCEL_NATIVE_STEP_OPS:
            step_lines = _render_step_as_excel_m(ident, prev, step)
            for sl in step_lines:
                lines[-1] += ","
                lines.append(sl)
        else:
            payload = json.dumps(step.params, ensure_ascii=False)
            lines[-1] += ","
            lines.append(f"    {ident} = Table.{step.op}({prev}, {payload})")
        prev = ident
    lines.append(f"in\n    {prev}")
    return "\n".join(lines)


def _detect_source_from_rhs(src_rhs: str) -> tuple[bool, str, dict[str, Any]]:
    source_kind = "range"
    source_params: dict[str, Any] = {}
    if m_csv := re.match(r'(?i)Csv\.Document\(File\.Contents\("((?:[^"]|"")*)"\)\)\s*$', src_rhs):
        return True, "csv", {"path": m_csv.group(1).replace('""', '"')}
    if m_json := re.match(r'(?i)Json\.Document\(File\.Contents\("((?:[^"]|"")*)"\)\)\s*$', src_rhs):
        return True, "json", {"path": m_json.group(1).replace('""', '"')}
    if m_html := re.match(r'(?i)Web\.Page\(File\.Contents\("((?:[^"]|"")*)"\)\)\s*$', src_rhs):
        return True, "html", {"path": m_html.group(1).replace('""', '"')}
    if m_sql := re.match(r'(?i)Sqlite\.Query\("((?:[^"]|"")*)",\s*"((?:[^"]|"")*)"\)\s*$', src_rhs):
        return True, "sqlite", {"db_path": m_sql.group(1).replace('""', '"'), "sql": m_sql.group(2).replace('""', '"')}
    if m_dir := re.match(r'(?i)Folder\.Files\("((?:[^"]|"")*)"\)\s*$', src_rhs):
        return True, "folder", {"dir_path": m_dir.group(1).replace('""', '"')}
    if m_cf := re.match(r'(?i)Folder\.Combine\("((?:[^"]|"")*)"(?:,\s*"((?:[^"]|"")*)")?\)\s*$', src_rhs):
        sp: dict[str, Any] = {"dir_path": m_cf.group(1).replace('""', '"')}
        if m_cf.group(2) is not None:
            sp["glob_pattern"] = m_cf.group(2).replace('""', '"')
        return True, "combine_folder", sp
    if m_wb := re.match(r'(?i)Excel\.Workbook\(File\.Contents\("((?:[^"]|"")*)"\)', src_rhs):
        return True, "excel_workbook", {"path": m_wb.group(1).replace('""', '"')}
    if m_odbc := re.match(r'(?i)Odbc\.Query\("((?:[^"]|"")*)",\s*"((?:[^"]|"")*)"\)\s*$', src_rhs):
        raw_conn = m_odbc.group(1).replace('""', '"')
        sp = {"sql": m_odbc.group(2).replace('""', '"')}
        m_bare_dsn = re.fullmatch(r"\s*DSN\s*=\s*\{?([^;{}]+)\}?\s*;?\s*", raw_conn, re.IGNORECASE)
        if m_bare_dsn:
            sp["dsn"] = m_bare_dsn.group(1).strip()
        else:
            sp["connection_string"] = raw_conn
        return True, "odbc", sp
    if m_rest := re.match(r'(?i)Rest\.Contents\("((?:[^"]|"")*)"\)\s*$', src_rhs):
        return True, "rest_api", {"url": m_rest.group(1).replace('""', '"')}
    if m_web := re.match(r'(?i)Web\.Contents\("((?:[^"]|"")*)"\)\s*$', src_rhs):
        return True, "web", {"url": m_web.group(1).replace('""', '"')}
    if m_rng := re.fullmatch(r'(?i)Excel\.CurrentWorkbook\(\)\{\[Name\s*=\s*"((?:[^"]|"")*)"\]\}\[Content\]\s*', src_rhs):
        return True, "range", {"ref": m_rng.group(1).replace('""', '"')}
    return False, source_kind, source_params


def _ast_m_step_to_query_step(sname: str, expected_prev: str, rhs_node: Any, ml: Any) -> QueryStep | None:
    if not isinstance(rhs_node, ml.MCall) or not isinstance(rhs_node.callee, ml.MVar):
        return None
    fn_name = rhs_node.callee.name
    args = rhs_node.args
    if not fn_name.startswith("Table."):
        return None
    op = fn_name[len("Table.") :]

    if op == "Combine" and len(args) == 1 and isinstance(args[0], ml.MList) and args[0].items:
        first = args[0].items[0]
        if not isinstance(first, ml.MVar) or first.name.lower() != expected_prev.lower():
            return None
        others = []
        for it in args[0].items[1:]:
            if not isinstance(it, ml.MVar):
                return None
            others.append(it.name)
        return QueryStep(op="AppendQueries", params={"queries": others}, name=sname)

    if not args or not isinstance(args[0], ml.MVar) or args[0].name.lower() != expected_prev.lower():
        return None

    def _lit(n: Any) -> tuple[bool, Any]:
        return ml.ast_literal_to_python(n)

    if op == "PromoteHeaders":
        return QueryStep(op="PromoteHeaders", params={}, name=sname)
    if op == "DemoteHeaders":
        return QueryStep(op="DemoteHeaders", params={}, name=sname)
    if op == "SelectColumns" and len(args) == 2:
        ok, cols = _lit(args[1])
        if ok:
            return QueryStep(op="SelectColumns", params={"columns": cols if isinstance(cols, list) else [cols]}, name=sname)
    if op == "RemoveColumns" and len(args) == 2:
        ok, cols = _lit(args[1])
        if ok:
            return QueryStep(op="RemoveColumns", params={"columns": cols if isinstance(cols, list) else [cols]}, name=sname)
    if op == "ReorderColumns" and len(args) == 2:
        ok, cols = _lit(args[1])
        if ok and isinstance(cols, list):
            return QueryStep(op="ReorderColumns", params={"columns": cols}, name=sname)
    if op == "RenameColumns" and len(args) == 2:
        ok, pairs = _lit(args[1])
        if ok and isinstance(pairs, list):
            return QueryStep(op="RenameColumns", params={"renames": pairs}, name=sname)
    if op == "Distinct":
        if len(args) == 1:
            return QueryStep(op="DistinctRows", params={"columns": []}, name=sname)
        if len(args) == 2:
            ok, cols = _lit(args[1])
            if ok:
                return QueryStep(op="DistinctRows", params={"columns": cols if isinstance(cols, list) else [cols]}, name=sname)
    if op == "FirstN" and len(args) == 2:
        ok, n = _lit(args[1])
        if ok and isinstance(n, int):
            return QueryStep(op="FirstN", params={"count": n}, name=sname)
    if op == "Skip" and len(args) == 2:
        ok, n = _lit(args[1])
        if ok and isinstance(n, int):
            return QueryStep(op="SkipRows", params={"count": n}, name=sname)
    if op in ("FillDown", "FillUp") and len(args) == 2:
        ok, cols = _lit(args[1])
        if ok and isinstance(cols, list):
            return QueryStep(op=op, params={"columns": cols}, name=sname)
    if op == "ReplaceValue" and len(args) == 5 and isinstance(args[3], ml.MVar):
        rep = args[3].name.lower()
        ok1, old_v = _lit(args[1])
        ok2, new_v = _lit(args[2])
        ok3, cols = _lit(args[4])
        if ok1 and ok2 and ok3 and rep in ("replacer.replacetext", "replacer.replacevalue"):
            return QueryStep(
                op="ReplaceValue",
                params={
                    "old_value": old_v,
                    "new_value": new_v,
                    "match_entire": rep == "replacer.replacevalue",
                    "columns": cols if isinstance(cols, list) else [cols],
                },
                name=sname,
            )
    if op == "TransformColumnTypes" and len(args) >= 2:
        ok, pairs = _lit(args[1])
        if ok and isinstance(pairs, list) and all(isinstance(p, list) and len(p) >= 2 for p in pairs):
            return QueryStep(op="ChangeType", params={"col_types": {str(p[0]): str(p[1]) for p in pairs}}, name=sname)
    if op == "TransformColumns" and len(args) == 2 and isinstance(args[1], ml.MList):
        rev_fn = {"Text.Upper": "upper", "Text.Lower": "lower", "Text.Proper": "proper", "Text.Trim": "trim", "Text.Clean": "clean"}
        tlist = []
        for it in args[1].items:
            if not isinstance(it, ml.MList) or len(it.items) < 2:
                return None
            ok_c, col_n = _lit(it.items[0])
            if not ok_c:
                return None
            fn_node = it.items[1]
            spec: dict[str, Any] = {"column": str(col_n)}
            if isinstance(fn_node, ml.MVar) and fn_node.name in rev_fn:
                spec["op"] = rev_fn[fn_node.name]
            else:
                spec["m_fn"] = ml.ast_to_m_str(fn_node)
            if len(it.items) > 2:
                ok_t, t_v = _lit(it.items[2])
                if ok_t:
                    spec["type"] = str(t_v)
            tlist.append(spec)
        return QueryStep(op="TransformColumns", params={"transforms": tlist}, name=sname)
    if op == "SelectRows" and len(args) == 2 and isinstance(args[1], ml.MLambda) and args[1].params == ("_",):
        return QueryStep(op="FilterRows", params={"m_expr": ml.ast_to_m_str(args[1].body)}, name=sname)
    if op == "AddColumn" and len(args) >= 3 and isinstance(args[2], ml.MLambda) and args[2].params == ("_",):
        ok_n, col_n = _lit(args[1])
        if ok_n:
            return QueryStep(op="AddCalculatedColumn", params={"name": str(col_n), "expression": ml.ast_to_m_str(args[2].body)}, name=sname)
    if op == "Sort" and len(args) == 2 and isinstance(args[1], ml.MList):
        specs = []
        for it in args[1].items:
            if isinstance(it, ml.MLiteral) and isinstance(it.value, str):
                specs.append([it.value, True])
            elif isinstance(it, ml.MList) and len(it.items) >= 1:
                ok_c, cn = _lit(it.items[0])
                if not ok_c:
                    return None
                asc = True
                if len(it.items) > 1 and isinstance(it.items[1], ml.MVar) and it.items[1].name.lower() == "order.descending":
                    asc = False
                specs.append([str(cn), asc])
            else:
                return None
        return QueryStep(op="SortRows", params={"specs": specs}, name=sname)
    if op == "Pivot" and len(args) in (4, 5):
        ok_a, attr_c = _lit(args[2])
        ok_v, val_c = _lit(args[3])
        if ok_a and ok_v:
            agg_name = "none"
            if len(args) == 5 and isinstance(args[4], ml.MVar):
                agg_name = {"List.Sum": "sum", "List.Average": "avg", "List.Count": "count", "List.Min": "min", "List.Max": "max"}.get(args[4].name, "")
                if not agg_name:
                    return None
            elif len(args) == 5:
                return None
            p_params: dict[str, Any] = {"attribute_col": str(attr_c), "value_col": str(val_c), "agg": agg_name}
            ok_pv, pv_list = _lit(args[1])
            if ok_pv and isinstance(pv_list, list):
                p_params["pivot_values"] = pv_list
            return QueryStep(op="PivotColumns", params=p_params, name=sname)
    if op in ("Unpivot", "UnpivotOtherColumns") and len(args) == 4:
        ok_cols, cols = _lit(args[1])
        ok_a, attr_c = _lit(args[2])
        ok_v, val_c = _lit(args[3])
        if ok_cols and ok_a and ok_v and isinstance(cols, list):
            if op == "UnpivotOtherColumns":
                return QueryStep(op="UnpivotColumns", params={"id_columns": cols, "attribute_col": str(attr_c), "value_col": str(val_c), "mode": "other"}, name=sname)
            return QueryStep(op="UnpivotColumns", params={"columns": cols, "attribute_col": str(attr_c), "value_col": str(val_c), "mode": "selected"}, name=sname)
    if op == "Group" and len(args) >= 3 and isinstance(args[2], ml.MList):
        ok_k, keys = _lit(args[1])
        if ok_k:
            key_list = keys if isinstance(keys, list) else [keys]
            aggs = []
            for it in args[2].items:
                if not isinstance(it, ml.MList) or len(it.items) < 2:
                    return None
                ok_an, aname = _lit(it.items[0])
                if not ok_an or not isinstance(it.items[1], ml.MLambda):
                    return None
                spec = {"name": str(aname), "m_agg": ml.ast_to_m_str(it.items[1])}
                if len(it.items) > 2:
                    ok_t, tv = _lit(it.items[2])
                    if ok_t:
                        spec["type"] = str(tv)
                aggs.append(spec)
            return QueryStep(op="GroupBy", params={"keys": key_list, "aggregations": aggs}, name=sname)
    if op == "NestedJoin" and len(args) in (5, 6) and isinstance(args[2], ml.MVar):
        ok_lk, lk = _lit(args[1])
        ok_rk, rk = _lit(args[3])
        ok_nc, nc = _lit(args[4])
        if ok_lk and ok_rk and ok_nc:
            jk = "left"
            if len(args) == 6 and isinstance(args[5], ml.MVar):
                jk = args[5].name.split(".")[-1].lower()
            return QueryStep(
                op="NestedJoin",
                params={
                    "left_keys": lk if isinstance(lk, list) else [lk],
                    "right_query": args[2].name,
                    "right_keys": rk if isinstance(rk, list) else [rk],
                    "new_column": str(nc),
                    "join_kind": jk,
                },
                name=sname,
            )
    if op == "ExpandTableColumn" and len(args) in (3, 4):
        ok_col, col = _lit(args[1])
        ok_cols, cols = _lit(args[2])
        ok_new = True
        new_cols = None
        if len(args) == 4:
            ok_new, new_cols = _lit(args[3])
        if ok_col and ok_cols and ok_new and isinstance(cols, list):
            params_e: dict[str, Any] = {"column": str(col), "columns": cols}
            if isinstance(new_cols, list):
                params_e["new_columns"] = new_cols
            return QueryStep(op="ExpandTableColumn", params=params_e, name=sname)
    if op == "SplitColumn" and len(args) in (3, 4) and isinstance(args[2], ml.MCall) and isinstance(args[2].callee, ml.MVar):
        if args[2].callee.name == "Splitter.SplitTextByDelimiter" and args[2].args:
            ok_col, col = _lit(args[1])
            ok_d, delim = _lit(args[2].args[0])
            ok_nc, ncols = (_lit(args[3]) if len(args) == 4 else (True, None))
            if ok_col and ok_d and ok_nc:
                sp_p: dict[str, Any] = {"column": str(col), "delimiter": str(delim)}
                if isinstance(ncols, list):
                    sp_p["new_columns"] = ncols
                return QueryStep(op="SplitColumn", params=sp_p, name=sname)
    if op == "CombineColumns" and len(args) == 4 and isinstance(args[2], ml.MCall) and isinstance(args[2].callee, ml.MVar):
        if args[2].callee.name == "Combiner.CombineTextByDelimiter" and args[2].args:
            ok_cols, cols = _lit(args[1])
            ok_sep, sep = _lit(args[2].args[0])
            ok_nn, nname = _lit(args[3])
            if ok_cols and ok_sep and ok_nn and isinstance(cols, list):
                return QueryStep(op="MergeColumns", params={"columns": cols, "separator": str(sep), "new_name": str(nname)}, name=sname)
    return None


def parse_m_script(name: str, script: str) -> PowerQueryDefinition:
    """Parse a legacy or authentic Excel Power Query M script into a ``PowerQueryDefinition``."""
    meta_params: dict[str, Any] = {}
    for raw_meta in re.findall(r"(?m)^\s*//\s*hms:source_params\s+(\{.*\})\s*$", script):
        try:
            parsed_meta = json.loads(raw_meta)
            if isinstance(parsed_meta, dict):
                meta_params.update(parsed_meta)
        except json.JSONDecodeError:
            pass

    clean_script = re.sub(
        r'"(?:[^"]|"")*"|(//[^\r\n]*)',
        lambda cm: cm.group(0) if cm.group(1) is None else "",
        script,
    )
    m = re.match(
        r'(?is)^\s*let\b(.*)\bin\b\s+(#?"(?:[^"]|"")+"|[A-Za-z_][A-Za-z0-9_]*)\s*(?:;.*)?$',
        clean_script.strip(),
    )

    # Fast legacy JSON-step path preserving Python-escaped payloads cleanly
    if m:
        body = m.group(1).strip()
        in_ident = m.group(2).strip().removeprefix('#"').removesuffix('"').replace('""', '"')
        steps_raw: list[str] = []
        cur: list[str] = []
        depth = 0
        in_str = False
        i = 0
        while i < len(body):
            ch = body[i]
            if ch == '"':
                if in_str and i + 1 < len(body) and body[i + 1] == '"':
                    cur.append('""')
                    i += 2
                    continue
                in_str = not in_str
                cur.append(ch)
            elif not in_str:
                if ch in "({[":
                    depth += 1
                    cur.append(ch)
                elif ch in ")}]":
                    depth = max(0, depth - 1)
                    cur.append(ch)
                elif ch == "," and depth == 0:
                    stmt = "".join(cur).strip()
                    if stmt:
                        steps_raw.append(stmt)
                    cur = []
                else:
                    cur.append(ch)
            else:
                cur.append(ch)
            i += 1
        if "".join(cur).strip():
            steps_raw.append("".join(cur).strip())

        if steps_raw and "=" in steps_raw[0]:
            src_lhs, src_rhs = steps_raw[0].split("=", 1)
            src_name = src_lhs.strip().removeprefix('#"').removesuffix('"').replace('""', '"')
            src_ok, source_kind, source_params = _detect_source_from_rhs(src_rhs.strip())
            parsed_legacy: list[QueryStep] = []
            all_legacy = src_ok and src_name.lower() == "source"
            for stmt in steps_raw[1:]:
                if "=" not in stmt:
                    all_legacy = False
                    break
                lhs, rhs = stmt.split("=", 1)
                sname = lhs.strip().removeprefix('#"').removesuffix('"').replace('""', '"')
                rhs_s = rhs.strip()
                m_call = re.match(r"Table\.([A-Za-z0-9_]+)\(([^,]+),\s*(\{.*\})\)\s*$", rhs_s, re.DOTALL)
                if m_call:
                    try:
                        parsed_legacy.append(
                            QueryStep(op=m_call.group(1), params=json.loads(m_call.group(3)), name=sname)
                        )
                        continue
                    except json.JSONDecodeError:
                        all_legacy = False
                        break
                if re.match(r"Table\.PromoteHeaders\([^)]+\)\s*$", rhs_s):
                    parsed_legacy.append(QueryStep(op="PromoteHeaders", params={}, name=sname))
                    continue
                all_legacy = False
                break

            last_name = steps_raw[-1].split("=", 1)[0].strip().removeprefix('#"').removesuffix('"').replace('""', '"') if steps_raw else ""
            if all_legacy and in_ident.lower() == last_name.lower():
                return PowerQueryDefinition(
                    name=name,
                    source_kind=source_kind,
                    source_params={**meta_params, **source_params},
                    steps=parsed_legacy,
                    m_code=script,
                )

    # Full Excel Power Query M AST path
    from hms_excel.data_tools import m_lang as ml

    try:
        ast_root = ml.parse_m_ast(script)
    except ml.MRuntimeError as exc:
        raise ValueError(str(exc)) from exc

    if isinstance(ast_root, ml.MLet) and ast_root.bindings:
        b0_name, b0_expr = ast_root.bindings[0]
        b0_rhs = ml.ast_to_m_str(b0_expr)
        src_ok, source_kind, source_params = _detect_source_from_rhs(b0_rhs)
        if (
            src_ok
            and b0_name.lower() == "source"
            and isinstance(ast_root.body, ml.MVar)
            and ast_root.body.name.lower() == ast_root.bindings[-1][0].lower()
        ):
            parsed_steps: list[QueryStep] = []
            prev_var = b0_name
            convertible = True
            for bname, bexpr in ast_root.bindings[1:]:
                qstep = _ast_m_step_to_query_step(bname, prev_var, bexpr, ml)
                if qstep is None:
                    convertible = False
                    break
                parsed_steps.append(qstep)
                prev_var = bname
            if convertible:
                return PowerQueryDefinition(
                    name=name,
                    source_kind=source_kind,
                    source_params={**meta_params, **source_params},
                    steps=parsed_steps,
                    m_code=script,
                )

    # Arbitrary real Excel M script (e.g. #table, Excel.Workbook navigation, NestedJoin, custom helpers)
    return PowerQueryDefinition(
        name=name,
        source_kind="m_script",
        source_params=dict(meta_params),
        steps=[],
        m_code=script,
    )


# ---------------------------------------------------------------------------
# Evaluation, Topological Refresh & OOXML customXml Store
# ---------------------------------------------------------------------------


def _eval_source(
    q: PowerQueryDefinition,
    bridge: Any | None,
    *,
    cancel_event: threading.Event | None = None,
    resolve_query: Callable[[str], TabularData] | None = None,
) -> TabularData:
    _check_cancelled(cancel_event)
    kind = q.source_kind.lower()
    sp = q.source_params
    if kind == "m_script":
        from hms_excel.data_tools.m_lang import evaluate_m_script

        script = q.m_code or sp.get("m_code", "")
        if not str(script).strip():
            raise ValueError(f"Power Query {q.name!r} has empty M script")
        return evaluate_m_script(
            str(script),
            bridge=bridge,
            resolve_query=resolve_query,
            cancel_event=cancel_event,
            source_params=sp,
        )
    if kind == "csv":
        return from_csv(
            sp["path"],
            delimiter=sp.get("delimiter"),
            encoding=str(sp.get("encoding", "auto")),
            has_header=bool(sp.get("has_header", True)),
        )
    if kind == "json":
        return from_json(sp["path"], record_path=sp.get("record_path"))
    if kind == "html":
        return from_html_table(
            sp["path"],
            table_index=int(sp.get("table_index", 0)),
            has_header=bool(sp.get("has_header", True)),
        )
    if kind == "sqlite":
        return from_sqlite(sp["db_path"], sp["sql"])
    if kind == "folder":
        return from_folder(sp["dir_path"], glob_pattern=str(sp.get("glob_pattern", "*")))
    if kind == "combine_folder":
        return combine_folder(
            sp["dir_path"],
            glob_pattern=str(sp.get("glob_pattern", "*")),
            recursive=bool(sp.get("recursive", False)),
            sheet=sp.get("sheet"),
            table=sp.get("table"),
            named_range=sp.get("named_range"),
            include_source_name=bool(sp.get("include_source_name", True)),
            encoding=str(sp.get("encoding", "auto")),
            delimiter=sp.get("delimiter"),
            password=sp.get("password"),
        )
    if kind == "excel_workbook":
        return from_excel_workbook(
            sp["path"],
            sheet=sp.get("sheet"),
            table=sp.get("table"),
            named_range=sp.get("named_range"),
            range_ref=sp.get("range_ref"),
            has_headers=bool(sp.get("has_headers", True)),
            password=sp.get("password"),
        )
    if kind == "web":
        return from_web(
            sp["url"],
            fmt=str(sp.get("fmt", "auto")),
            table_index=int(sp.get("table_index", 0)),
            allow_private_network=bool(sp.get("allow_private_network", False)),
            lan_allowlist=sp.get("lan_allowlist"),
            cancel_event=cancel_event,
        )
    if kind == "rest_api":
        return from_rest_api(
            sp["url"],
            method=str(sp.get("method", "GET")),
            headers=sp.get("headers"),
            params=sp.get("params"),
            json_body=sp.get("json_body"),
            auth_type=str(sp.get("auth_type", "none")),
            auth_token=sp.get("auth_token"),
            api_key_header=str(sp.get("api_key_header", "X-API-Key")),
            api_key_in=str(sp.get("api_key_in", "header")),
            api_key_param=str(sp.get("api_key_param", "api_key")),
            pagination_mode=str(sp.get("pagination_mode", "none")),
            next_link_path=sp.get("next_link_path"),
            page_param=str(sp.get("page_param", "page")),
            page_size_param=sp.get("page_size_param"),
            page_size=sp.get("page_size"),
            start_page=int(sp.get("start_page", 1)),
            cursor_param=str(sp.get("cursor_param", "cursor")),
            cursor_path=sp.get("cursor_path"),
            data_path=sp.get("data_path"),
            max_pages=int(sp.get("max_pages", 50)),
            timeout=float(sp.get("timeout", 15.0)),
            allow_private_network=bool(sp.get("allow_private_network", False)),
            lan_allowlist=sp.get("lan_allowlist"),
            cancel_event=cancel_event,
        )
    if kind == "odbc":
        return from_odbc(
            str(sp.get("connection_string", "")),
            str(sp["sql"]),
            dsn=sp.get("dsn"),
            username=sp.get("username"),
            password=sp.get("password"),
            max_rows=int(sp.get("max_rows", 100_000)),
            login_timeout=int(sp.get("login_timeout", 10)),
            backend=str(sp.get("backend", "auto")),
        )
    if kind == "range":
        if bridge is None:
            raise ValueError("Sheet range query requires an active WorkbookBridge")
        if isinstance(bridge, _SnapshotBridge):
            return bridge.get_range(sp.get("sheet"), str(sp["ref"]))
        return from_sheet_range(bridge, sp.get("sheet"), str(sp["ref"]))
    raise ValueError(f"Unsupported Power Query source_kind: {kind!r}")


class _SnapshotBridge:
    """Thread-safe pure-Python snapshot of workbook range sources for background QThread evaluation."""

    def __init__(self, range_map: dict[tuple[str, str], TabularData]) -> None:
        self._range_map = range_map

    def get_range(self, sheet: str | None, ref_or_table: str) -> TabularData:
        key = ((sheet or "").strip().lower(), ref_or_table.strip().lower())
        if key in self._range_map:
            return self._range_map[key].copy()
        alt = ("", ref_or_table.strip().lower())
        if alt in self._range_map:
            return self._range_map[alt].copy()
        raise ValueError(f"Snapshotted sheet range or table not found: {ref_or_table!r}")


def build_query_snapshot(bridge: Any, queries: list[PowerQueryDefinition]) -> _SnapshotBridge:
    """Capture worksheet/table ranges referenced by ``queries`` on the main thread."""
    range_map: dict[tuple[str, str], TabularData] = {}

    def _capture(sh: str | None, ref: str) -> None:
        key = ((str(sh) if sh else "").strip().lower(), ref.strip().lower())
        if key in range_map or not ref.strip():
            return
        try:
            range_map[key] = from_sheet_range(bridge, sh, ref)
        except Exception:  # noqa: BLE001
            pass

    has_m_script = False
    for q in queries:
        kind_l = q.source_kind.lower()
        if kind_l == "range":
            _capture(q.source_params.get("sheet"), str(q.source_params.get("ref", "")))
        elif kind_l == "m_script" or q.m_code:
            has_m_script = True
            for ref_m in re.findall(r'(?i)Excel\.CurrentWorkbook\(\)\{\[Name\s*=\s*"((?:[^"]|"")*)"\]\}', q.m_code or ""):
                _capture(q.source_params.get("sheet"), ref_m.replace('""', '"'))
    if has_m_script and hasattr(bridge, "list_tables"):
        try:
            for tbl in bridge.list_tables(sheet=None):
                tname = str(tbl.get("name", ""))
                if tname:
                    _capture(None, tname)
        except Exception:  # noqa: BLE001
            pass
    return _SnapshotBridge(range_map)


def evaluate_query(
    query: PowerQueryDefinition,
    *,
    bridge: Any | None = None,
    all_queries: dict[str, PowerQueryDefinition] | None = None,
    _visiting: set[str] | None = None,
    _cache: dict[str, TabularData] | None = None,
    cancel_event: threading.Event | None = None,
    progress_cb: Callable[[str], None] | None = None,
) -> TabularData:
    """Evaluate ``query`` recursively with dependency resolution and cycle detection."""
    _check_cancelled(cancel_event)
    qmap = all_queries or {}
    qmap_low = {k.lower(): k for k in qmap}
    visiting = set() if _visiting is None else set(_visiting)
    cache = {} if _cache is None else _cache
    if query.name in cache:
        return cache[query.name].copy()
    if query.name in visiting:
        raise ValueError(f"Circular Power Query dependency detected at {query.name!r}")
    visiting.add(query.name)

    def _resolve_dep(dep_name: str) -> TabularData:
        _check_cancelled(cancel_event)
        canon = dep_name if dep_name in qmap else qmap_low.get(dep_name.lower())
        if canon is None:
            raise KeyError(f"Referenced Power Query not found: {dep_name!r}")
        return evaluate_query(
            qmap[canon],
            bridge=bridge,
            all_queries=qmap,
            _visiting=visiting,
            _cache=cache,
            cancel_event=cancel_event,
            progress_cb=progress_cb,
        )

    if progress_cb is not None:
        progress_cb(f"Loading source for {query.name}...")
    cur = _eval_source(query, bridge, cancel_event=cancel_event, resolve_query=_resolve_dep)
    for idx, step in enumerate(query.steps, start=1):
        _check_cancelled(cancel_event)
        if progress_cb is not None:
            progress_cb(f"{query.name}: applying step {idx}/{len(query.steps)} ({step.op})...")
        cur = apply_step(cur, step, resolve_query=_resolve_dep, cancel_event=cancel_event)
    cache[query.name] = cur.copy()
    return cur


def _pq_slot_paths(slot_num: int) -> tuple[str, str, str]:
    return (
        f"customXml/item{slot_num}.xml",
        f"customXml/itemProps{slot_num}.xml",
        f"customXml/_rels/item{slot_num}.xml.rels",
    )


def _find_owned_pq_slot(bridge: Any) -> tuple[int, tuple[str, str, str]] | None:
    for part in sorted(bridge.list_custom_parts(), key=str.lower):
        m = re.fullmatch(r"customXml/item(\d+)\.xml", part, flags=re.IGNORECASE)
        if not m:
            continue
        raw = bridge.get_custom_part(part)
        if not raw:
            continue
        try:
            root = ET.fromstring(raw.decode("utf-8"))
        except (UnicodeDecodeError, ET.ParseError):
            continue
        tag = root.tag.split("}")[-1] if "}" in root.tag else root.tag
        if tag == "HmsPowerQueries":
            idx = int(m.group(1))
            return idx, (part, f"customXml/itemProps{idx}.xml", f"customXml/_rels/item{idx}.xml.rels")
    return None


def _allocate_pq_slot(bridge: Any) -> tuple[int, tuple[str, str, str]]:
    owned = _find_owned_pq_slot(bridge)
    if owned is not None:
        return owned
    existing_lower = {p.lower() for p in bridge.list_custom_parts()}
    idx = 1
    while True:
        item_p, props_p, rels_p = _pq_slot_paths(idx)
        if (
            item_p.lower() not in existing_lower
            and props_p.lower() not in existing_lower
            and rels_p.lower() not in existing_lower
        ):
            return idx, (item_p, props_p, rels_p)
        idx += 1


def save_queries_to_workbook(bridge: Any, queries: list[PowerQueryDefinition]) -> None:
    """Serialize all workbook queries into an owned ``customXml/itemN.xml`` slot."""
    if not queries:
        owned = _find_owned_pq_slot(bridge)
        if owned is None:
            return
        _, (item_p, props_p, rels_p) = owned
        bridge.remove_custom_part(item_p)
        bridge.remove_custom_part(props_p)
        bridge.remove_custom_part(rels_p)
        return

    slot_num, (item_p, props_p, rels_p) = _allocate_pq_slot(bridge)
    root = ET.Element("HmsPowerQueries", {"version": "1", "schema": CUSTOM_XML_NS})
    for q in queries:
        el = ET.SubElement(root, "Query", {"name": q.name})
        el.text = json.dumps(q.to_dict(), ensure_ascii=False)
    item_bytes = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    props_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<ds:datastoreItem ds:itemID="{QUERY_ITEM_UUID}" '
        'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">'
        f'<ds:schemaRefs><ds:schemaRef ds:uri="{CUSTOM_XML_NS}"/></ds:schemaRefs>'
        "</ds:datastoreItem>"
    ).encode("utf-8")
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{REL_CUSTOM_XML_PROPS}" Target="itemProps{slot_num}.xml"/>'
        "</Relationships>"
    ).encode("utf-8")

    bridge.set_custom_part(
        item_p,
        item_bytes,
        content_type="application/xml",
        workbook_rel_type=REL_CUSTOM_XML,
    )
    bridge.set_custom_part(
        props_p,
        props_xml,
        content_type=CT_CUSTOM_XML_PROPS,
        workbook_rel_type=None,
    )
    bridge.set_custom_part(rels_p, rels_xml)


def load_queries_from_workbook(bridge: Any) -> list[PowerQueryDefinition]:
    """Read serialized Power Query definitions from our owned ``customXml`` part safely."""
    owned = _find_owned_pq_slot(bridge)
    if owned is None:
        return []
    _, (item_p, _, _) = owned
    raw = bridge.get_custom_part(item_p)
    if not raw:
        return []
    try:
        root = ET.fromstring(raw.decode("utf-8"))
    except (UnicodeDecodeError, ET.ParseError):
        return []
    out: list[PowerQueryDefinition] = []
    for child in root.findall("Query"):
        if not child.text:
            continue
        try:
            data = json.loads(child.text)
            if isinstance(data, dict):
                out.append(PowerQueryDefinition.from_dict(data))
        except (json.JSONDecodeError, KeyError, TypeError, ValueError):
            continue
    return out


def _cell_input_text(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    return str(v)


def load_query_to_sheet(
    bridge: Any,
    query: PowerQueryDefinition,
    *,
    all_queries: list[PowerQueryDefinition] | None = None,
    persist: bool = True,
    precomputed: TabularData | None = None,
) -> TabularData:
    """Evaluate ``query``, materialize result into worksheet/table/Data Model, and persist metadata."""
    qlist = list(all_queries) if all_queries is not None else load_queries_from_workbook(bridge)
    qmap = {q.name: q for q in qlist}
    qmap[query.name] = query
    result = precomputed if precomputed is not None else evaluate_query(query, bridge=bridge, all_queries=qmap)

    if query.load_to_model and not query.target_sheet:
        model_tbl = query.model_table or query.name
        with bridge.undo_group(f"Load Power Query {query.name}"):
            bridge.add_data_model_table(model_tbl, list(result.columns), result.rows)
            if persist:
                updated = [q for q in qlist if q.name != query.name] + [query]
                save_queries_to_workbook(bridge, updated)
        return result

    requested_sheet = query.target_sheet or bridge.active_sheet()
    canonical_sheet = next(
        (s for s in bridge.sheet_names() if s.lower() == requested_sheet.lower()),
        None,
    )
    target_sheet = canonical_sheet or requested_sheet
    query.target_sheet = target_sheet

    r0 = max(0, int(query.target_row))
    c0 = max(0, int(query.target_col))
    table_name = query.table_name or f"Query_{re.sub(r'[^A-Za-z0-9_]', '_', query.name)}"
    query.table_name = table_name

    existing_tbl = next(
        (t for t in bridge.list_tables(sheet=None) if t.get("name", "").lower() == table_name.lower()),
        None,
    )

    with bridge.undo_group(f"Load Power Query {query.name}"):
        if canonical_sheet is None:
            bridge.add_sheet(target_sheet)
        ncols = len(result.columns)
        grid_rows: list[list[str]] = [[str(c) for c in result.columns]] if ncols > 0 else []
        for row in result.rows:
            if ncols > 0:
                grid_rows.append([_cell_input_text(row[i] if i < len(row) else None) for i in range(ncols)])
        end_r = r0 + len(grid_rows) - 1 if grid_rows else r0 - 1
        end_c = c0 + ncols - 1 if ncols > 0 else c0 - 1
        want_table = bool(query.create_table and ncols > 0 and end_r >= r0 + 1)

        if existing_tbl is not None:
            es = str(existing_tbl["sheet"])
            er0, ec0, er1, ec1 = (int(x) for x in existing_tbl["range"])
            if es.lower() != target_sheet.lower() or not want_table:
                bridge.delete_table(existing_tbl["name"], sheet=es)
                existing_tbl = None
            bridge.clear_ranges(mode="contents", ranges=[(er0, ec0, er1, ec1)], sheet=es)

        if ncols > 0:
            edits = [
                (r0 + dr, c0 + dc, grid_rows[dr][dc])
                for dr in range(len(grid_rows))
                for dc in range(ncols)
            ]
            bridge.set_range_inputs(edits, sheet=target_sheet)
            if want_table:
                if existing_tbl is not None:
                    bridge.resize_table(existing_tbl["name"], r0, c0, end_r, end_c, sheet=target_sheet)
                else:
                    bridge.create_table(
                        r0,
                        c0,
                        end_r,
                        end_c,
                        name=table_name,
                        has_headers=True,
                        sheet=target_sheet,
                    )

        if query.load_to_model:
            model_tbl = query.model_table or query.name
            src_ref = None
            if ncols > 0 and end_r >= r0:
                src_ref = f"{_idx_to_col_letters(c0)}{r0 + 1}:{_idx_to_col_letters(end_c)}{end_r + 1}"
            bridge.add_data_model_table(
                model_tbl,
                list(result.columns),
                result.rows,
                source_sheet=target_sheet,
                source_ref=src_ref,
            )

        if persist:
            updated = [q for q in qlist if q.name != query.name] + [query]
            save_queries_to_workbook(bridge, updated)
    return result


def _idx_to_col_letters(idx: int) -> str:
    n = int(idx) + 1
    chars: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        chars.append(chr(ord("A") + rem))
    return "".join(reversed(chars))


def _query_dependencies(q: PowerQueryDefinition, all_queries: list[PowerQueryDefinition]) -> list[str]:
    deps: list[str] = []
    for s in q.steps:
        if s.op in ("MergeJoin", "NestedJoin") and "right_query" in s.params:
            deps.append(str(s.params["right_query"]))
        elif s.op == "AppendQueries":
            deps.extend(str(n) for n in s.params.get("queries", []))
    if q.source_kind.lower() == "range":
        ref_txt = str(q.source_params.get("ref", "")).strip()
        ref_sheet = str(q.source_params.get("sheet", "")).strip()
        if "!" in ref_txt and not ref_sheet:
            ref_sheet = ref_txt.rsplit("!", 1)[0].strip().strip("'")
        ref_low = ref_txt.lower()
        sh_low = ref_sheet.lower()
        for other in all_queries:
            if other.name == q.name:
                continue
            if other.table_name and other.table_name.lower() == ref_low:
                deps.append(other.name)
            elif sh_low and other.target_sheet and other.target_sheet.lower() == sh_low:
                deps.append(other.name)
    if q.m_code:
        from hms_excel.data_tools.m_lang import extract_m_dependencies

        known = {other.name for other in all_queries if other.name != q.name}
        for dep in extract_m_dependencies(q.m_code, known):
            if dep not in deps:
                deps.append(dep)
    return deps


def topological_query_order(queries: list[PowerQueryDefinition]) -> list[str]:
    """Return query names ordered so dependencies evaluate before dependents."""
    qmap = {q.name: q for q in queries}
    deps = {q.name: _query_dependencies(q, queries) for q in queries}
    order: list[str] = []
    state: dict[str, int] = {}

    def _visit(name: str) -> None:
        st = state.get(name, 0)
        if st == 1:
            raise ValueError(f"Circular Power Query dependency detected at {name!r}")
        if st == 2:
            return
        state[name] = 1
        for dep in deps.get(name, []):
            if dep in qmap:
                _visit(dep)
        state[name] = 2
        order.append(name)

    for q in queries:
        _visit(q.name)
    return order


def evaluate_all_queries_snapshot(
    snapshot_bridge: _SnapshotBridge,
    queries: list[PowerQueryDefinition],
    *,
    cancel_event: threading.Event | None = None,
    progress_cb: Callable[[str], None] | None = None,
) -> dict[str, TabularData]:
    """Evaluate all workbook queries purely off-thread using pre-captured range snapshots."""
    if not queries:
        return {}
    qmap = {q.name: q for q in queries}
    order = topological_query_order(queries)
    cache: dict[str, TabularData] = {}
    results: dict[str, TabularData] = {}
    for name in order:
        _check_cancelled(cancel_event)
        q = qmap[name]
        # If range query reads an upstream query output sheet/table, reuse its evaluated cache entry
        if q.source_kind.lower() == "range":
            ref_txt = str(q.source_params.get("ref", "")).strip()
            ref_sheet = str(q.source_params.get("sheet", "")).strip()
            if "!" in ref_txt and not ref_sheet:
                ref_sheet = ref_txt.rsplit("!", 1)[0].strip().strip("'")
            for other_name, other_res in cache.items():
                other_q = qmap.get(other_name)
                if other_q and (
                    (other_q.table_name and other_q.table_name.lower() == ref_txt.lower())
                    or (ref_sheet and other_q.target_sheet and other_q.target_sheet.lower() == ref_sheet.lower())
                ):
                    key = ((str(q.source_params.get("sheet") or "")).strip().lower(), ref_txt.lower())
                    snapshot_bridge._range_map[key] = other_res.copy()
                    break
        res = evaluate_query(
            q,
            bridge=snapshot_bridge,
            all_queries=qmap,
            _cache=cache,
            cancel_event=cancel_event,
            progress_cb=progress_cb,
        )
        results[name] = res
    return results


def refresh_all_queries(
    bridge: Any,
    *,
    cancel_event: threading.Event | None = None,
    progress_cb: Callable[[str], None] | None = None,
    precomputed_results: dict[str, TabularData] | None = None,
) -> dict[str, TabularData]:
    """Refresh every stored Power Query in topological dependency order."""
    queries = load_queries_from_workbook(bridge)
    if not queries:
        return {}
    qmap = {q.name: q for q in queries}
    order = topological_query_order(queries)

    cache: dict[str, TabularData] = {}
    results: dict[str, TabularData] = {}
    with bridge.undo_group("Refresh All Power Queries"):
        for name in order:
            _check_cancelled(cancel_event)
            q = qmap[name]
            if precomputed_results is not None and name in precomputed_results:
                res = precomputed_results[name].copy()
            else:
                res = evaluate_query(
                    q,
                    bridge=bridge,
                    all_queries=qmap,
                    _cache=cache,
                    cancel_event=cancel_event,
                    progress_cb=progress_cb,
                )
            if q.target_sheet:
                load_query_to_sheet(bridge, q, all_queries=queries, persist=False, precomputed=res)
            elif q.load_to_model:
                model_tbl = q.model_table or q.name
                bridge.add_data_model_table(model_tbl, list(res.columns), res.rows)
            results[name] = res
    return results


def refresh_all_workbook(
    bridge: Any,
    *,
    progress_cb: Callable[[str], None] | None = None,
    cancel_event: threading.Event | None = None,
    precomputed_results: dict[str, TabularData] | None = None,
) -> dict[str, Any]:
    """Run full workbook DAG refresh inside one atomic ``undo_group``.

    Order:
      1. Power Query connections (topological DAG -> sheet tables / Data Model)
      2. Formula recalculation pass 1
      3. Power Pivot Data Model tables (dimension-first topological order + DAX recalc)
      4. PivotCaches, PivotTables, Slicers, and Timelines
      5. Formula recalculation pass 2 + Charts & Sparklines signal emission
    """
    def _notify(msg: str) -> None:
        if progress_cb is not None:
            progress_cb(msg)

    queries_res: dict[str, TabularData] = {}
    model_tables: list[str] = []
    refreshed_cids: list[int] = []
    refreshed_pids: list[int] = []
    charts_count = 0
    spark_count = 0

    with bridge.undo_group("Refresh All Data"):
        _check_cancelled(cancel_event)
        _notify("Refreshing Power Query connections...")
        queries_res = refresh_all_queries(
            bridge,
            cancel_event=cancel_event,
            progress_cb=progress_cb,
            precomputed_results=precomputed_results,
        )

        _check_cancelled(cancel_event)
        bridge.recalculate()

        _check_cancelled(cancel_event)
        _notify("Refreshing Power Pivot Data Model...")
        if hasattr(bridge, "refresh_data_model"):
            model_tables = list(bridge.refresh_data_model())

        _check_cancelled(cancel_event)
        _notify("Refreshing PivotTables & Timelines...")
        pivots = list(bridge.list_pivot_tables(all_sheets=True))
        seen_cids: set[int] = set()
        for pt in pivots:
            _check_cancelled(cancel_event)
            cid = pt.get("cache_id")
            if cid is not None:
                c_int = int(cid)
                if c_int not in seen_cids:
                    seen_cids.add(c_int)
                    bridge.refresh_pivot_cache(c_int)
                    refreshed_cids.append(c_int)
            refreshed_pids.append(int(pt["id"]))

        # Also catch orphan PivotCaches if present without active PivotTables
        for cache_info in bridge.list_pivot_caches():
            _check_cancelled(cancel_event)
            c_int = int(cache_info["id"])
            if c_int not in seen_cids:
                seen_cids.add(c_int)
                bridge.refresh_pivot_cache(c_int)
                refreshed_cids.append(c_int)

        _check_cancelled(cancel_event)
        _notify("Refreshing Formulas, Charts & Sparklines...")
        bridge.recalculate()
        if hasattr(bridge, "_emit_charts_if_present"):
            bridge._emit_charts_if_present(bridge.active_sheet())
        charts = bridge.list_charts(None)
        charts_count = len(charts)
        for sh in bridge.sheet_names():
            if hasattr(bridge, "list_sparkline_groups"):
                spark_count += len(bridge.list_sparkline_groups(sh))

    return {
        "queries": list(queries_res.keys()),
        "model_tables": model_tables,
        "pivot_caches": refreshed_cids,
        "pivots": refreshed_pids,
        "charts": charts_count,
        "sparkline_groups": spark_count,
    }
