"""Lightweight Office.js runtime powered by PySide6.QtQml.QJSEngine (~5.5 MB, zero Chromium)."""

from __future__ import annotations

from contextlib import AbstractContextManager
from dataclasses import dataclass, field
import json
from pathlib import Path
import re
import time
from typing import Any
from xml.etree import ElementTree

from PySide6.QtCore import QCoreApplication, QObject, Slot

from hms_excel.bridge import WorkbookBridge, col_to_letters, coord_to_a1, parse_a1_or_range

_COLOR_NAMES: dict[str, int] = {
    "black": 0x000000,
    "white": 0xFFFFFF,
    "red": 0xFF0000,
    "green": 0x008000,
    "blue": 0x0000FF,
    "yellow": 0xFFFF00,
    "orange": 0xFFA500,
    "gray": 0x808080,
    "grey": 0x808080,
    "lightgray": 0xD3D3D3,
}

_REGEX_PREV_KW = frozenset(
    {
        "return",
        "yield",
        "throw",
        "typeof",
        "void",
        "delete",
        "in",
        "instanceof",
        "case",
        "else",
        "do",
        "of",
    }
)


def _parse_hex_color(raw: Any) -> int | None:
    if raw is None:
        return None
    if isinstance(raw, int):
        return raw & 0xFFFFFF
    s = str(raw).strip().lower()
    if s in _COLOR_NAMES:
        return _COLOR_NAMES[s]
    if s.startswith("#"):
        s = s[1:]
    if len(s) == 3 and all(ch in "0123456789abcdef" for ch in s):
        s = "".join(ch * 2 for ch in s)
    if len(s) == 6 and all(ch in "0123456789abcdef" for ch in s):
        return int(s, 16)
    return None


@dataclass(slots=True)
class OfficeManifestInfo:
    """Parsed metadata from an Office Add-in XML ``manifest.xml``."""

    addin_id: str = ""
    version: str = "1.0.0.0"
    provider_name: str = ""
    display_name: str = "Office.js Add-in"
    description: str = ""
    source_location: str = ""
    permissions: str = "ReadWriteDocument"
    local_script: str = ""
    local_html: str = ""
    source_dir: str = ""


@dataclass(slots=True)
class OfficeJsExecutionResult:
    """Outcome of running an Office.js script inside ``QJSEngine``."""

    ok: bool
    logs: list[str] = field(default_factory=list)
    synced_batches: int = 0
    error: str | None = None
    return_value: Any = None


def _extract_attr_or_text(root: ElementTree.Element, tag_local: str) -> str:
    for el in root.iter():
        local = el.tag.split("}", 1)[-1]
        if local == tag_local:
            dv = el.attrib.get("DefaultValue")
            if dv:
                return dv.strip()
            if el.text and el.text.strip():
                return el.text.strip()
    return ""


def _resolve_contained_path(base_dir: Path, anchor_dir: Path, raw_rel: str) -> Path:
    base_res = base_dir.resolve()
    target = (anchor_dir / raw_rel).resolve()
    if not target.is_relative_to(base_res):
        raise ValueError(f"Manifest path '{raw_rel}' escapes manifest directory")
    return target


def parse_office_manifest(source: str | Path) -> OfficeManifestInfo:
    """Parse an Office Add-in ``manifest.xml`` and enforce manifest-directory containment."""
    base_dir: Path | None = None
    raw_text = str(source)
    p = Path(source) if not raw_text.lstrip().startswith("<") else None
    if p is not None and p.is_file():
        base_dir = p.parent.resolve()
        raw_text = p.read_text(encoding="utf-8", errors="replace")

    root = ElementTree.fromstring(raw_text)
    info = OfficeManifestInfo(
        addin_id=_extract_attr_or_text(root, "Id"),
        version=_extract_attr_or_text(root, "Version") or "1.0.0.0",
        provider_name=_extract_attr_or_text(root, "ProviderName"),
        display_name=_extract_attr_or_text(root, "DisplayName") or "Office.js Add-in",
        description=_extract_attr_or_text(root, "Description"),
        source_location=_extract_attr_or_text(root, "SourceLocation"),
        permissions=_extract_attr_or_text(root, "Permissions") or "ReadWriteDocument",
    )

    if base_dir is not None and info.source_location and "://" not in info.source_location:
        if Path(info.source_location).is_absolute():
            raise ValueError(f"Manifest SourceLocation '{info.source_location}' must be relative")
        rel_html = _resolve_contained_path(base_dir, base_dir, info.source_location)
        if rel_html.is_file():
            info.source_dir = str(rel_html.parent)
            html_txt = rel_html.read_text(encoding="utf-8", errors="replace")
            info.local_html = html_txt
            scripts: list[str] = []
            for m in re.finditer(
                r"<script(?:\s+[^>]*)?>(.*?)</script>",
                html_txt,
                flags=re.IGNORECASE | re.DOTALL,
            ):
                inline = m.group(1).strip()
                if inline:
                    scripts.append(inline)
            for m in re.finditer(
                r'<script[^>]+src=["\']([^"\']+)["\'][^>]*>',
                html_txt,
                flags=re.IGNORECASE,
            ):
                src_rel = m.group(1).strip()
                if "://" not in src_rel and "office.js" not in src_rel.lower():
                    if Path(src_rel).is_absolute():
                        raise ValueError(f"Script src '{src_rel}' escapes manifest directory")
                    js_file = _resolve_contained_path(base_dir, rel_html.parent, src_rel)
                    if js_file.is_file():
                        scripts.append(js_file.read_text(encoding="utf-8", errors="replace"))
            info.local_script = "\n".join(scripts)

    return info


def _regex_can_start(src: str, slash_idx: int) -> bool:
    j = slash_idx - 1
    while j >= 0 and src[j].isspace():
        j -= 1
    if j < 0:
        return True
    ch = src[j]
    if ch in "([,{,;:=+-*%!&|^~<>?":
        return True
    if ch.isalnum() or ch in ("_", "$"):
        k = j
        while k >= 0 and (src[k].isalnum() or src[k] in ("_", "$")):
            k -= 1
        return src[k + 1 : j + 1] in _REGEX_PREV_KW
    return False


def _skip_non_code(src: str, i: int) -> int | None:
    """If ``src[i]`` starts a string, comment, or regex literal, return end index after it."""
    n = len(src)
    ch = src[i]
    if ch in ("'", '"', "`"):
        quote = ch
        i += 1
        while i < n:
            if src[i] == "\\":
                i += 2
                continue
            if src[i] == quote:
                return i + 1
            i += 1
        return n
    if ch == "/" and i + 1 < n and src[i + 1] == "/":
        nl = src.find("\n", i + 2)
        return n if nl < 0 else nl + 1
    if ch == "/" and i + 1 < n and src[i + 1] == "*":
        end = src.find("*/", i + 2)
        return n if end < 0 else end + 2
    if ch == "/" and _regex_can_start(src, i):
        j = i + 1
        in_class = False
        while j < n:
            rc = src[j]
            if rc == "\\":
                j += 2
                continue
            if rc == "[":
                in_class = True
            elif rc == "]" and in_class:
                in_class = False
            elif rc == "/" and not in_class:
                j += 1
                while j < n and src[j].isalpha():
                    j += 1
                return j
            elif rc in ("\n", "\r"):
                break
            j += 1
    return None


def _find_matching_delim(src: str, open_idx: int, open_ch: str, close_ch: str) -> int:
    depth = 0
    i = open_idx
    n = len(src)
    while i < n:
        skipped = _skip_non_code(src, i)
        if skipped is not None:
            i = skipped
            continue
        ch = src[i]
        if ch == open_ch:
            depth += 1
        elif ch == close_ch:
            depth -= 1
            if depth == 0:
                return i
        i += 1
    return -1


def _find_concise_arrow_end(src: str, start: int) -> int:
    """Find end index of a concise arrow body ``async x => expr`` respecting nesting."""
    i = start
    n = len(src)
    p_d = b_d = c_d = 0
    while i < n:
        skipped = _skip_non_code(src, i)
        if skipped is not None:
            i = skipped
            continue
        ch = src[i]
        if ch == "(":
            p_d += 1
        elif ch == ")":
            if p_d == 0:
                return i
            p_d -= 1
        elif ch == "[":
            b_d += 1
        elif ch == "]":
            if b_d == 0:
                return i
            b_d -= 1
        elif ch == "{":
            c_d += 1
        elif ch == "}":
            if c_d == 0:
                return i
            c_d -= 1
        elif p_d == 0 and b_d == 0 and c_d == 0 and ch in (";", ",", "\n", "\r"):
            return i
        i += 1
    return n


def _is_await_stop_char(body: str, j: int) -> bool:
    ch = body[j]
    if ch in (";", ",", "\n", "\r", "?", ":", "+", "*", "/", "%", "<", ">", "=", "&", "|", "^"):
        return True
    if ch == "-" and (j + 1 >= len(body) or body[j + 1] != ">"):
        return True
    return False


def _replace_await_in_generator(body: str) -> str:
    """Replace ``await <unary-expr>`` inside a generator body recursively."""
    out: list[str] = []
    i = 0
    n = len(body)
    while i < n:
        skipped = _skip_non_code(body, i)
        if skipped is not None:
            out.append(body[i:skipped])
            i = skipped
            continue
        if body.startswith("await", i):
            prev_ok = i == 0 or not (body[i - 1].isalnum() or body[i - 1] in ("_", "$"))
            after = i + 5
            next_ok = after < n and (body[after].isspace() or body[after] in ("(", "["))
            if prev_ok and next_ok:
                j = after
                while j < n and body[j].isspace():
                    j += 1
                # Handle nested `await await x` cleanly
                expr_start = j
                p_depth = b_depth = c_depth = 0
                if body.startswith("await", j) and j + 5 < n and (
                    body[j + 5].isspace() or body[j + 5] == "("
                ):
                    inner_rest = _replace_await_in_generator(body[j:])
                    out.append(f"(yield ({inner_rest}))")
                    return "".join(out)
                while j < n:
                    sk = _skip_non_code(body, j)
                    if sk is not None:
                        j = sk
                        continue
                    ec = body[j]
                    if ec == "(":
                        p_depth += 1
                    elif ec == ")":
                        if p_depth == 0:
                            break
                        p_depth -= 1
                    elif ec == "[":
                        b_depth += 1
                    elif ec == "]":
                        if b_depth == 0:
                            break
                        b_depth -= 1
                    elif ec == "{":
                        c_depth += 1
                    elif ec == "}":
                        if c_depth == 0:
                            break
                        c_depth -= 1
                    elif p_depth == 0 and b_depth == 0 and c_depth == 0:
                        if j > expr_start and _is_await_stop_char(body, j):
                            break
                        if body.startswith("in", j) and j > expr_start and not (
                            body[j - 1].isalnum() or body[j - 1] == "_"
                        ):
                            break
                    j += 1
                raw_expr = body[expr_start:j].strip()
                expr = _replace_await_in_generator(raw_expr)
                out.append(f"(yield ({expr}))")
                i = j
                continue
        out.append(body[i])
        i += 1
    return "".join(out)


def _inject_loop_guards(js_code: str) -> str:
    """Insert lightweight ``__hmsTick();`` guards at loop headers to prevent runaway hangs."""
    out: list[str] = []
    i = 0
    n = len(js_code)
    while i < n:
        skipped = _skip_non_code(js_code, i)
        if skipped is not None:
            out.append(js_code[i:skipped])
            i = skipped
            continue
        matched_kw = None
        for kw in ("while", "for"):
            if js_code.startswith(kw, i):
                prev_ok = i == 0 or not (js_code[i - 1].isalnum() or js_code[i - 1] in ("_", "$"))
                after = i + len(kw)
                next_ok = after < n and (js_code[after].isspace() or js_code[after] == "(")
                if prev_ok and next_ok:
                    matched_kw = kw
                    break
        if matched_kw:
            p = i + len(matched_kw)
            while p < n and js_code[p].isspace():
                p += 1
            if p < n and js_code[p] == "(":
                p_close = _find_matching_delim(js_code, p, "(", ")")
                if p_close > p:
                    q = p_close + 1
                    while q < n and js_code[q].isspace():
                        q += 1
                    if q < n and js_code[q] == "{":
                        out.append(js_code[i : q + 1])
                        out.append("__hmsTick();")
                        i = q + 1
                        continue
        out.append(js_code[i])
        i += 1
    return "".join(out)


def transpile_async_await(js_code: str) -> str:
    """Transform ES2017 ``async``/``await`` forms into ES6 generator runners for V4 ``QJSEngine``."""
    out: list[str] = []
    i = 0
    n = len(js_code)
    while i < n:
        skipped = _skip_non_code(js_code, i)
        if skipped is not None:
            out.append(js_code[i:skipped])
            i = skipped
            continue

        if js_code.startswith("async", i):
            prev_ok = i == 0 or not (js_code[i - 1].isalnum() or js_code[i - 1] in ("_", "$", "."))
            after = i + 5
            next_ok = after < n and js_code[after].isspace()
            if prev_ok and next_ok:
                rest = js_code[after:].lstrip()
                rest_start = n - len(rest)

                # 1. async function [name](params) { body }
                m_fn = re.match(r"^function\s*([A-Za-z_$][A-Za-z0-9_$]*)?\s*\(([^)]*)\)\s*\{", rest)
                if m_fn:
                    abs_open = rest_start + rest.find("{", m_fn.end() - 1)
                    abs_close = _find_matching_delim(js_code, abs_open, "{", "}")
                    if abs_close > abs_open:
                        fname = m_fn.group(1) or ""
                        params = m_fn.group(2)
                        inner = transpile_async_await(js_code[abs_open + 1 : abs_close])
                        inner = _replace_await_in_generator(inner)
                        if fname:
                            out.append(f"var {fname} = __hmsAsync(function*({params}) {{{inner}}});")
                        else:
                            out.append(f"__hmsAsync(function*({params}) {{{inner}}})")
                        i = abs_close + 1
                        continue

                # 2. async (params) => { body } OR async x => { body }
                m_arr = re.match(r"^(?:\(([^)]*)\)|([A-Za-z_$][A-Za-z0-9_$]*))\s*=>\s*\{", rest)
                if m_arr:
                    abs_open = rest_start + rest.find("{", m_arr.end() - 1)
                    abs_close = _find_matching_delim(js_code, abs_open, "{", "}")
                    if abs_close > abs_open:
                        params = m_arr.group(1) if m_arr.group(1) is not None else m_arr.group(2)
                        inner = transpile_async_await(js_code[abs_open + 1 : abs_close])
                        inner = _replace_await_in_generator(inner)
                        out.append(f"__hmsAsync(function*({params}) {{{inner}}})")
                        i = abs_close + 1
                        continue

                # 3. Concise arrow: async (params) => expr OR async x => expr
                m_concise = re.match(r"^(?:\(([^)]*)\)|([A-Za-z_$][A-Za-z0-9_$]*))\s*=>\s*(?!\{)", rest)
                if m_concise:
                    params = m_concise.group(1) if m_concise.group(1) is not None else m_concise.group(2)
                    expr_start = rest_start + m_concise.end()
                    expr_end = _find_concise_arrow_end(js_code, expr_start)
                    inner = transpile_async_await(js_code[expr_start:expr_end])
                    inner = _replace_await_in_generator(inner)
                    out.append(f"__hmsAsync(function*({params}) {{ return ({inner}); }})")
                    i = expr_end
                    continue

                # 4. Object/method shorthand: async run(ctx) { body }
                m_method = re.match(r"^([A-Za-z_$][A-Za-z0-9_$]*)\s*\(([^)]*)\)\s*\{", rest)
                if m_method:
                    mname = m_method.group(1)
                    params = m_method.group(2)
                    abs_open = rest_start + rest.find("{", m_method.end() - 1)
                    abs_close = _find_matching_delim(js_code, abs_open, "{", "}")
                    if abs_close > abs_open:
                        inner = transpile_async_await(js_code[abs_open + 1 : abs_close])
                        inner = _replace_await_in_generator(inner)
                        out.append(f"{mname}: __hmsAsync(function*({params}) {{{inner}}})")
                        i = abs_close + 1
                        continue

        out.append(js_code[i])
        i += 1
    return _inject_loop_guards("".join(out))


def _format_cell_display(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val)


class _HmsOfficeHostProxy(QObject):
    """QObject bridge exposed as ``__hmsHost`` inside ``QJSEngine``."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        *,
        deadline_monotonic: float,
        parent: QObject | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._deadline_monotonic = deadline_monotonic
        self._open_undo_cms: list[AbstractContextManager[Any]] = []
        self.logs: list[str] = []
        self.synced_batches: int = 0
        self.done: bool = False
        self.error: str | None = None

    @Slot()
    def beginBatch(self) -> None:  # noqa: N802
        cm = self._bridge.undo_group("Office.js Add-in")
        cm.__enter__()
        self._open_undo_cms.append(cm)

    @Slot(bool)
    def endBatch(self, ok: bool) -> None:  # noqa: N802
        if not self._open_undo_cms:
            return
        cm = self._open_undo_cms.pop()
        if ok:
            cm.__exit__(None, None, None)
        else:
            err = RuntimeError(self.error or "Office.js batch aborted")
            cm.__exit__(RuntimeError, err, None)

    def cleanup_open_batches(self, *, ok: bool) -> None:
        while self._open_undo_cms:
            self.endBatch(ok)

    @Slot(result=bool)
    def shouldAbort(self) -> bool:  # noqa: N802
        return time.monotonic() > self._deadline_monotonic

    @Slot(str)
    def log(self, text: str) -> None:
        self.logs.append(str(text))

    @Slot(str)
    def reportDone(self, err: str) -> None:  # noqa: N802
        self.done = True
        self.error = err or None

    @Slot(str, result=str)
    def executeSync(self, payload_json: str) -> str:  # noqa: N802
        payload = json.loads(payload_json or "{}")
        ops: list[dict[str, Any]] = payload.get("ops") or []
        reads: list[dict[str, Any]] = payload.get("reads") or []

        try:
            if self.shouldAbort():
                raise TimeoutError("Office.js script execution exceeded deadline")
            for op in ops:
                kind = str(op.get("op", ""))
                if kind == "add_sheet":
                    name = str(op.get("name", "")).strip()
                    if name:
                        self._bridge.add_sheet(name, switch=False)
                elif kind == "set_values":
                    self._apply_grid_edit(op, as_formula=False)
                elif kind == "set_formulas":
                    self._apply_grid_edit(op, as_formula=True)
                elif kind == "set_number_format":
                    self._apply_num_format(op)
                elif kind == "set_style":
                    self._apply_style(op)
                elif kind == "clear_range":
                    sh = str(op.get("sheet") or self._bridge.active_sheet())
                    (r0, c0), (r1, c1) = parse_a1_or_range(str(op["address"]))
                    self._bridge.clear_ranges("all", [(r0, c0, r1, c1)], sheet=sh)
                elif kind == "add_table":
                    sh = str(op.get("sheet") or self._bridge.active_sheet())
                    (r0, c0), (r1, c1) = parse_a1_or_range(str(op["address"]))
                    has_headers = bool(op.get("hasHeaders", True))
                    name = op.get("name") or None
                    self._bridge.create_table(
                        r0,
                        c0,
                        r1,
                        c1,
                        name=str(name) if name else None,
                        has_headers=has_headers,
                        sheet=sh,
                    )
            if ops or reads:
                self.synced_batches += 1

            read_results: list[dict[str, Any]] = []
            for rd in reads:
                rk = str(rd.get("kind", "range"))
                if rk == "active_sheet":
                    read_results.append({"id": rd["id"], "name": self._bridge.active_sheet()})
                elif rk == "sheet_names":
                    read_results.append({"id": rd["id"], "names": self._bridge.sheet_names()})
                elif rk == "used_range":
                    sh = str(rd.get("sheet") or self._bridge.active_sheet())
                    b = self._bridge.used_range(sh)
                    if b is None:
                        addr = "A1"
                    else:
                        (br0, bc0), (br1, bc1) = b
                        addr = (
                            coord_to_a1(br0, bc0)
                            if (br0, bc0) == (br1, bc1)
                            else f"{coord_to_a1(br0, bc0)}:{coord_to_a1(br1, bc1)}"
                        )
                    read_results.append({"id": rd["id"], "address": f"{sh}!{addr}"})
                elif rk == "range":
                    sh = str(rd.get("sheet") or self._bridge.active_sheet())
                    addr = str(rd["address"])
                    (r0, c0), (r1, c1) = parse_a1_or_range(addr)
                    values: list[list[Any]] = []
                    formulas: list[list[str]] = []
                    texts: list[list[str]] = []
                    for r in range(r0, r1 + 1):
                        v_row: list[Any] = []
                        f_row: list[str] = []
                        t_row: list[str] = []
                        for c in range(c0, c1 + 1):
                            raw_in = self._bridge.get_cell_raw(r, c, sheet=sh) or ""
                            val = self._bridge.get_cell_value(r, c, sheet=sh)
                            disp = self._bridge.get_cell_display(r, c, sheet=sh)
                            v_row.append(val)
                            f_row.append(raw_in if raw_in.startswith("=") else "")
                            t_row.append(disp if disp is not None else _format_cell_display(val))
                        values.append(v_row)
                        formulas.append(f_row)
                        texts.append(t_row)
                    read_results.append(
                        {
                            "id": rd["id"],
                            "address": f"{sh}!{col_to_letters(c0)}{r0 + 1}"
                            if (r0, c0) == (r1, c1)
                            else f"{sh}!{col_to_letters(c0)}{r0 + 1}:{col_to_letters(c1)}{r1 + 1}",
                            "rowCount": r1 - r0 + 1,
                            "columnCount": c1 - c0 + 1,
                            "values": values,
                            "formulas": formulas,
                            "text": texts,
                        }
                    )
            return json.dumps({"ok": True, "reads": read_results})
        except Exception as exc:  # noqa: BLE001
            return json.dumps({"ok": False, "error": str(exc)})

    def _apply_grid_edit(self, op: dict[str, Any], *, as_formula: bool) -> None:
        sh = str(op.get("sheet") or self._bridge.active_sheet())
        (r0, c0), (r1, c1) = parse_a1_or_range(str(op["address"]))
        matrix = op.get("data") or []
        edits: list[tuple[int, int, str]] = []
        for dr in range(r1 - r0 + 1):
            row_vals = matrix[dr] if dr < len(matrix) else []
            for dc in range(c1 - c0 + 1):
                v = row_vals[dc] if dc < len(row_vals) else ""
                if v is None:
                    raw = ""
                elif isinstance(v, bool):
                    raw = "TRUE" if v else "FALSE"
                else:
                    raw = str(v)
                if as_formula and raw and not raw.startswith("="):
                    raw = f"={raw}"
                edits.append((r0 + dr, c0 + dc, raw))
        if edits:
            self._bridge.set_range_inputs(edits, sheet=sh)

    def _apply_num_format(self, op: dict[str, Any]) -> None:
        sh = str(op.get("sheet") or self._bridge.active_sheet())
        (r0, c0), (r1, c1) = parse_a1_or_range(str(op["address"]))
        matrix = op.get("data") or []
        for dr in range(r1 - r0 + 1):
            row_vals = matrix[dr] if dr < len(matrix) else []
            for dc in range(c1 - c0 + 1):
                fmt = row_vals[dc] if dc < len(row_vals) else None
                if fmt is not None:
                    self._bridge.apply_style_range(
                        r0 + dr,
                        c0 + dc,
                        r0 + dr,
                        c0 + dc,
                        {"num_format": str(fmt)},
                        sheet=sh,
                    )

    def _apply_style(self, op: dict[str, Any]) -> None:
        sh = str(op.get("sheet") or self._bridge.active_sheet())
        (r0, c0), (r1, c1) = parse_a1_or_range(str(op["address"]))
        patch: dict[str, Any] = {}
        if op.get("fill") is not None:
            rgb = _parse_hex_color(op["fill"])
            if rgb is not None:
                patch["fill_rgb"] = rgb
        if op.get("fontColor") is not None:
            rgb = _parse_hex_color(op["fontColor"])
            if rgb is not None:
                patch["font_rgb"] = rgb
        if op.get("bold") is not None:
            patch["bold"] = bool(op["bold"])
        if op.get("italic") is not None:
            patch["italic"] = bool(op["italic"])
        if patch:
            self._bridge.apply_style_range(r0, c0, r1, c1, patch, sheet=sh)


_OFFICE_JS_PREAMBLE = r"""
var __hmsStepCounter = 0;
function __hmsTick() {
  if ((++__hmsStepCounter & 255) === 0 && __hmsHost.shouldAbort()) {
    throw new Error("Office.js script execution exceeded deadline");
  }
}
function __hmsAsync(genFn) {
  return function() {
    var self = this, args = arguments;
    return new Promise(function(resolve, reject) {
      var gen;
      try { gen = genFn.apply(self, args); } catch (e) { reject(e); return; }
      function step(method, val) {
        try {
          __hmsTick();
          var res = gen[method](val);
          if (res.done) { resolve(res.value); }
          else {
            Promise.resolve(res.value).then(
              function(v) { step("next", v); },
              function(e) { step("throw", e); }
            );
          }
        } catch (err) { reject(err); }
      }
      step("next");
    });
  };
}
var console = {
  log: function() {
    var parts = [];
    for (var i = 0; i < arguments.length; i++) {
      var a = arguments[i];
      parts.push(typeof a === "object" && a !== null ? JSON.stringify(a) : String(a));
    }
    __hmsHost.log(parts.join(" "));
  },
  warn: function() { console.log.apply(console, arguments); },
  error: function() { console.log.apply(console, arguments); }
};
function __splitSheetAddr(raw, defSheet) {
  var s = String(raw || "A1").trim();
  var bang = s.lastIndexOf("!");
  if (bang >= 0) {
    var sh = s.slice(0, bang).trim().replace(/^'+|'+$/g, "");
    return { sheet: sh || defSheet, addr: s.slice(bang + 1).trim() };
  }
  return { sheet: defSheet, addr: s };
}
var __hmsNextId = 1;
function __mkRangeProxy(ctx, sheetName, addr, preloadedAddr) {
  var id = "r" + (__hmsNextId++);
  var _addr = addr || "A1";
  var _sheet = sheetName || "";
  var _obj = {
    _id: id,
    _sheet: _sheet,
    _addr: _addr,
    _values: null,
    _formulas: null,
    _text: null,
    _numFmt: null,
    address: preloadedAddr || ((_sheet ? _sheet + "!" : "") + _addr),
    rowCount: 1,
    columnCount: 1,
    format: {
      fill: {
        _color: null,
        get color() { return this._color; },
        set color(v) {
          this._color = v;
          ctx._ops.push({ op: "set_style", sheet: _obj._sheet, address: _obj._addr, fill: v });
        }
      },
      font: {
        _color: null,
        _bold: null,
        _italic: null,
        get color() { return this._color; },
        set color(v) {
          this._color = v;
          ctx._ops.push({ op: "set_style", sheet: _obj._sheet, address: _obj._addr, fontColor: v });
        },
        get bold() { return this._bold; },
        set bold(v) {
          this._bold = !!v;
          ctx._ops.push({ op: "set_style", sheet: _obj._sheet, address: _obj._addr, bold: !!v });
        },
        get italic() { return this._italic; },
        set italic(v) {
          this._italic = !!v;
          ctx._ops.push({ op: "set_style", sheet: _obj._sheet, address: _obj._addr, italic: !!v });
        }
      }
    },
    load: function(props) {
      var list = Array.isArray(props) ? props : [String(props || "values")];
      ctx._reads.push({ kind: "range", id: id, sheet: _obj._sheet, address: _obj._addr, props: list, target: _obj });
      return _obj;
    },
    clear: function() {
      ctx._ops.push({ op: "clear_range", sheet: _obj._sheet, address: _obj._addr });
    }
  };
  Object.defineProperty(_obj, "values", {
    get: function() { return _obj._values; },
    set: function(v) { _obj._values = v; ctx._ops.push({ op: "set_values", sheet: _obj._sheet, address: _obj._addr, data: v }); }
  });
  Object.defineProperty(_obj, "formulas", {
    get: function() { return _obj._formulas; },
    set: function(v) { _obj._formulas = v; ctx._ops.push({ op: "set_formulas", sheet: _obj._sheet, address: _obj._addr, data: v }); }
  });
  Object.defineProperty(_obj, "numberFormat", {
    get: function() { return _obj._numFmt; },
    set: function(v) { _obj._numFmt = v; ctx._ops.push({ op: "set_number_format", sheet: _obj._sheet, address: _obj._addr, data: v }); }
  });
  Object.defineProperty(_obj, "text", {
    get: function() { return _obj._text; },
    set: function(v) { _obj._text = v; }
  });
  return _obj;
}
function __mkWorksheetProxy(ctx, sheetName, isActive) {
  var id = "s" + (__hmsNextId++);
  var _ws = {
    _id: id,
    name: sheetName || "",
    load: function(props) {
      if (isActive && !_ws.name) {
        ctx._reads.push({ kind: "active_sheet", id: id, target: _ws });
      }
      return _ws;
    },
    getRange: function(addr) {
      var sp = __splitSheetAddr(addr, _ws.name);
      return __mkRangeProxy(ctx, sp.sheet, sp.addr, null);
    },
    getUsedRange: function() {
      var rp = __mkRangeProxy(ctx, _ws.name, "A1", null);
      ctx._reads.push({ kind: "used_range", id: rp._id, sheet: _ws.name, target: rp });
      return rp;
    },
    tables: {
      add: function(addrOrRange, hasHeaders) {
        var rawAddr = typeof addrOrRange === "string" ? addrOrRange : (addrOrRange._addr || "A1");
        var sp = __splitSheetAddr(rawAddr, _ws.name || (addrOrRange._sheet || ""));
        var tbl = { name: "" };
        var opObj = { op: "add_table", sheet: sp.sheet, address: sp.addr, hasHeaders: hasHeaders !== false, name: "" };
        ctx._ops.push(opObj);
        Object.defineProperty(tbl, "name", {
          get: function() { return opObj.name; },
          set: function(n) { opObj.name = String(n || ""); }
        });
        return tbl;
      }
    }
  };
  return _ws;
}
function __createRequestContext() {
  var ctx = {
    _ops: [],
    _reads: [],
    workbook: {
      worksheets: {
        items: [],
        getActiveWorksheet: function() { return __mkWorksheetProxy(ctx, "", true); },
        getItem: function(name) { return __mkWorksheetProxy(ctx, String(name), false); },
        add: function(name) {
          var n = String(name || "");
          ctx._ops.push({ op: "add_sheet", name: n });
          return __mkWorksheetProxy(ctx, n, false);
        },
        load: function(props) {
          ctx._reads.push({ kind: "sheet_names", id: "ws_list", target: ctx.workbook.worksheets });
          return ctx.workbook.worksheets;
        }
      },
      tables: {
        add: function(addrOrRange, hasHeaders) {
          return ctx.workbook.worksheets.getActiveWorksheet().tables.add(addrOrRange, hasHeaders);
        }
      }
    },
    sync: function() {
      var sendOps = ctx._ops.splice(0, ctx._ops.length);
      var pendingReads = ctx._reads.splice(0, ctx._reads.length);
      var readSpecs = pendingReads.map(function(r) {
        return { kind: r.kind, id: r.id, sheet: r.sheet || "", address: r.address || "" };
      });
      var payloadStr = JSON.stringify({ ops: sendOps, reads: readSpecs });
      var applySync = function(parsed) {
        if (!parsed.ok) {
          return Promise.reject(new Error(parsed.error || "Excel.sync failed"));
        }
        var resById = {};
        (parsed.reads || []).forEach(function(it) { resById[it.id] = it; });
        pendingReads.forEach(function(pr) {
          var r = resById[pr.id];
          if (!r) return;
          if (pr.kind === "active_sheet") {
            pr.target.name = r.name || "";
          } else if (pr.kind === "sheet_names") {
            pr.target.items = (r.names || []).map(function(nm) { return __mkWorksheetProxy(ctx, nm, false); });
          } else if (pr.kind === "used_range") {
            var sp = __splitSheetAddr(r.address || "A1", pr.target._sheet);
            pr.target._sheet = sp.sheet;
            pr.target._addr = sp.addr;
            pr.target.address = r.address;
          } else if (pr.kind === "range") {
            pr.target._values = r.values;
            pr.target._formulas = r.formulas;
            pr.target._text = r.text;
            pr.target.address = r.address;
            pr.target.rowCount = r.rowCount;
            pr.target.columnCount = r.columnCount;
          }
        });
        return Promise.resolve();
      };
      if (typeof __hmsHost.executeSyncAsync === "function") {
        return __hmsHost.executeSyncAsync(payloadStr).then(function(raw) {
          return applySync(JSON.parse(raw));
        });
      }
      return applySync(JSON.parse(__hmsHost.executeSync(payloadStr)));
    }
  };
  return ctx;
}
var __hmsPendingCount = 0;
var __hmsTopDone = false;
var __hmsPendingErr = "";
function __hmsCheckDone() {
  if (__hmsTopDone && __hmsPendingCount === 0) {
    __hmsHost.reportDone(__hmsPendingErr);
  }
}
function __hmsTrackPromise(p) {
  __hmsPendingCount++;
  Promise.resolve(p).then(
    function() {
      __hmsPendingCount--;
      __hmsCheckDone();
    },
    function(e) {
      if (!__hmsPendingErr) {
        __hmsPendingErr = ((e && e.message) ? String(e.message) + "\n" : "") + ((e && e.stack) ? String(e.stack) : String(e));
      }
      __hmsPendingCount--;
      __hmsCheckDone();
    }
  );
  return p;
}
var Office = {
  HostType: { Excel: "Excel" },
  PlatformType: { PC: "PC" },
  context: { document: {} },
  onReady: function(cb) {
    if (typeof cb === "function") {
      return __hmsTrackPromise(new Promise(function(resolve, reject) {
        try {
          resolve(cb({ host: Office.HostType.Excel, platform: Office.PlatformType.PC }));
        } catch (e) {
          reject(e);
        }
      }));
    }
    return Promise.resolve({ host: Office.HostType.Excel, platform: Office.PlatformType.PC });
  }
};
var Excel = {
  run: function(cb) {
    var ctx = __createRequestContext();
    __hmsHost.beginBatch();
    var batchPromise = new Promise(function(resolve, reject) {
      try {
        resolve(cb(ctx));
      } catch (e) {
        reject(e);
      }
    }).then(
      function(val) {
        __hmsHost.endBatch(true);
        return val;
      },
      function(err) {
        __hmsHost.endBatch(false);
        throw err;
      }
    );
    return __hmsTrackPromise(batchPromise);
  }
};
"""


class OfficeJsRuntime:
    """Lazy-initialized lightweight Office.js executor backed by ``PySide6.QtQml.QJSEngine``."""

    def __init__(self, bridge: WorkbookBridge) -> None:
        self._bridge = bridge

    def run_script(self, js_code: str, *, timeout_ms: int = 5000) -> OfficeJsExecutionResult:
        """Execute ``js_code`` inside an isolated ``QJSEngine`` with ``Office`` and ``Excel`` globals."""
        from PySide6.QtQml import QJSEngine

        if QCoreApplication.instance() is None:
            raise RuntimeError("OfficeJsRuntime requires an active QCoreApplication / QApplication")

        deadline = time.monotonic() + max(0.05, timeout_ms / 1000.0)
        engine = QJSEngine()
        proxy = _HmsOfficeHostProxy(self._bridge, deadline_monotonic=deadline)
        engine.globalObject().setProperty("__hmsHost", engine.newQObject(proxy))

        try:
            pre_res = engine.evaluate(_OFFICE_JS_PREAMBLE, "officejs_preamble.js")
            if pre_res.isError():
                return OfficeJsExecutionResult(
                    ok=False,
                    logs=proxy.logs,
                    synced_batches=proxy.synced_batches,
                    error=f"Office.js preamble error: {pre_res.toString()}",
                )

            transpiled = transpile_async_await(js_code)
            wrapped = (
                "(function(){\n"
                "  var __ret;\n"
                "  try {\n"
                f"    __ret = (function(){{\n{transpiled}\n}})();\n"
                "    __hmsTrackPromise(__ret);\n"
                "  } catch (e) {\n"
                "    if (!__hmsPendingErr) __hmsPendingErr = ((e && e.message) ? String(e.message) + \"\\n\" : \"\") + ((e && e.stack) ? String(e.stack) : String(e));\n"
                "  }\n"
                "  __hmsTopDone = true;\n"
                "  __hmsCheckDone();\n"
                "})();"
            )
            ev = engine.evaluate(wrapped, "officejs_addin.js")
            if ev.isError():
                return OfficeJsExecutionResult(
                    ok=False,
                    logs=proxy.logs,
                    synced_batches=proxy.synced_batches,
                    error=f"{ev.toString()} (line {ev.property('lineNumber').toInt()})",
                )

            while not proxy.done and time.monotonic() < deadline:
                QCoreApplication.processEvents()

            if not proxy.done and proxy.error is None:
                proxy.error = "Office.js script timed out or async promise did not settle"
        finally:
            proxy.cleanup_open_batches(ok=proxy.error is None and proxy.done)

        return OfficeJsExecutionResult(
            ok=proxy.error is None,
            logs=proxy.logs,
            synced_batches=proxy.synced_batches,
            error=proxy.error,
        )


_WEBVIEW2_HOST_SHIM = """
(function() {
  if (window.__hmsHostWebView2Installed) return;
  window.__hmsHostWebView2Installed = true;
  var _nextRpcId = 1;
  var _pendingRpc = {};
  window.__hmsResolveSync = function(rpcId, rawResult) {
    var entry = _pendingRpc[rpcId];
    if (!entry) return;
    delete _pendingRpc[rpcId];
    entry.resolve(String(rawResult || "{}"));
  };
  window.__hmsHost = {
    beginBatch: function() {
      window.chrome.webview.postMessage({ type: "beginBatch" });
    },
    endBatch: function(ok, err) {
      window.chrome.webview.postMessage({ type: "endBatch", ok: !!ok, error: err ? String(err) : "" });
    },
    log: function(text) {
      window.chrome.webview.postMessage({ type: "log", text: String(text || "") });
    },
    reportDone: function(err) {
      window.chrome.webview.postMessage({ type: "reportDone", error: err ? String(err) : "" });
    },
    executeSyncAsync: function(payloadStr) {
      var id = _nextRpcId++;
      return new Promise(function(resolve, reject) {
        _pendingRpc[id] = { resolve: resolve, reject: reject };
        window.chrome.webview.postMessage({ type: "executeSync", id: id, payload: payloadStr });
      });
    }
  };
})();
"""


def build_webview2_bridge_script() -> str:
    """Return full ES2020 Office.js + WebView2 RPC bridge script for Edge Chromium DOM."""
    return f"{_WEBVIEW2_HOST_SHIM}\n{_OFFICE_JS_PREAMBLE}"


def wrap_html_for_webview2(
    html: str,
    manifest_dir: Path | str | None = None,
    *,
    strip_scripts: bool = False,
) -> str:
    """Prepare HTML with contained local scripts and injected Edge WebView2 ``Excel.run`` bridge."""
    rendered = str(html or "")
    base = Path(manifest_dir).resolve() if manifest_dir is not None else None
    if strip_scripts:
        rendered = re.sub(
            r"<script(?:\s+[^>]*)?>.*?</script>",
            "",
            rendered,
            flags=re.IGNORECASE | re.DOTALL,
        )
    elif base is not None:
        def _inline_local_src(match: re.Match[str]) -> str:
            rel = match.group(1).strip()
            if (
                "://" in rel
                or "office.js" in rel.lower()
                or rel.startswith("/")
                or rel.startswith("\\")
                or Path(rel).is_absolute()
            ):
                return ""
            try:
                js_file = _resolve_contained_path(base, base, rel)
            except ValueError:
                return ""
            if js_file.is_file():
                raw_js = js_file.read_text(encoding="utf-8", errors="replace")
                body = re.sub(r"</script\b", r"<\/script", raw_js, flags=re.IGNORECASE)
                return f"<script>\n{body}\n</script>"
            return ""

        rendered = re.sub(
            r'<script[^>]+src=["\']([^"\']+)["\'][^>]*>\s*</script>',
            _inline_local_src,
            rendered,
            flags=re.IGNORECASE,
        )

    safe_bridge_js = re.sub(r"</script\b", r"<\/script", build_webview2_bridge_script(), flags=re.IGNORECASE)
    bridge_tag = "<script>\n" + safe_bridge_js + "\n</script>"
    head_m = re.search(r"<head[^>]*>", rendered, flags=re.IGNORECASE)
    if head_m:
        pos = head_m.end()
        return f"{rendered[:pos]}\n{bridge_tag}\n{rendered[pos:]}"
    html_m = re.search(r"<html[^>]*>", rendered, flags=re.IGNORECASE)
    if html_m:
        pos = html_m.end()
        return f"{rendered[:pos]}\n<head>{bridge_tag}</head>\n{rendered[pos:]}"
    return f"<!DOCTYPE html><html><head>{bridge_tag}</head><body>{rendered}</body></html>"


class OfficeJsWebView2Dispatcher:
    """Routes ``window.chrome.webview.postMessage`` Office.js RPC calls to ``WorkbookBridge``."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        execute_js_fn: Any,
        *,
        on_log: Any = None,
        on_batch_done: Any = None,
    ) -> None:
        self._bridge = bridge
        self._execute_js = execute_js_fn
        self._on_log = on_log
        self._on_batch_done = on_batch_done
        self._proxy: _HmsOfficeHostProxy | None = None
        self._done_flag: bool = False
        self._batch_active: bool = False
        self._last_error: str | None = None
        self._logs: list[str] = []
        self._batches: int = 0

    def is_batch_active(self) -> bool:
        """Return whether a WebView2 ``Excel.run`` batch/undo group is still open."""
        return self._batch_active

    def cleanup(self) -> None:
        """Cleanly close any active WebView2 undo-group batch."""
        self._batch_active = False
        if self._proxy is not None:
            self._proxy.cleanup_open_batches(ok=False)
            self._proxy = None

    def reset_run_state(self, timeout_ms: int = 5000) -> None:
        self._batch_active = False
        if self._proxy is not None:
            self._proxy.cleanup_open_batches(ok=False)
        deadline = time.monotonic() + max(0.05, timeout_ms / 1000.0)
        self._proxy = _HmsOfficeHostProxy(self._bridge, deadline_monotonic=deadline)
        self._done_flag = False
        self._last_error = None
        self._logs.clear()
        self._batches = 0

    def _ensure_proxy(self) -> _HmsOfficeHostProxy:
        if self._proxy is None:
            self._proxy = _HmsOfficeHostProxy(self._bridge, deadline_monotonic=time.monotonic() + 30.0)
        else:
            # Extend interactive deadline cleanly so live DOM button clicks work anytime
            self._proxy._deadline_monotonic = max(self._proxy._deadline_monotonic, time.monotonic() + 10.0)
        return self._proxy

    def handle_message(self, raw_payload: str) -> None:
        try:
            msg = json.loads(raw_payload)
        except Exception:  # noqa: BLE001
            return
        if not isinstance(msg, dict):
            return
        kind = str(msg.get("type", ""))
        proxy = self._ensure_proxy()
        if kind == "beginBatch":
            self._batch_active = True
            proxy.beginBatch()
        elif kind == "executeSync":
            req_id = int(msg.get("id", 0))
            res_json = proxy.executeSync(str(msg.get("payload", "{}")))
            self._batches = proxy.synced_batches
            self._execute_js(f"window.__hmsResolveSync({req_id}, {json.dumps(res_json)});")
        elif kind == "endBatch":
            ok = bool(msg.get("ok", True))
            err = str(msg.get("error", "") or "")
            if err and not ok:
                proxy.error = err
                self._last_error = err
            proxy.endBatch(ok)
            self._batch_active = False
            self._batches = proxy.synced_batches
            if self._on_batch_done is not None:
                self._on_batch_done(ok, err, proxy.synced_batches)
        elif kind == "log":
            line = str(msg.get("text", ""))
            proxy.log(line)
            self._logs.append(line)
            if self._on_log is not None:
                self._on_log(line)
        elif kind == "reportDone":
            err = str(msg.get("error", "") or "")
            proxy.reportDone(err)
            if err:
                self._last_error = err
            self._done_flag = True

    def run_script_in_webview(
        self,
        js_code: str,
        *,
        timeout_ms: int = 5000,
    ) -> OfficeJsExecutionResult:
        """Execute ``js_code`` inside live Edge WebView2 DOM and return settled result."""
        if QCoreApplication.instance() is None:
            raise RuntimeError("WebView2 Office.js execution requires QCoreApplication")
        self.reset_run_state(timeout_ms=timeout_ms)
        deadline = time.monotonic() + max(0.05, timeout_ms / 1000.0)
        wrapped = (
            "(function(){\n"
            "  __hmsPendingCount = 0; __hmsTopDone = false; __hmsPendingErr = '';\n"
            "  var __ret;\n"
            "  try {\n"
            f"    __ret = (function(){{\n{js_code}\n}})();\n"
            "    if (__ret && typeof __ret.then === 'function') { __hmsTrackPromise(__ret); }\n"
            "  } catch (e) {\n"
            "    if (!__hmsPendingErr) __hmsPendingErr = ((e && e.message) ? String(e.message) + '\\n' : '') + ((e && e.stack) ? String(e.stack) : String(e));\n"
            "  }\n"
            "  __hmsTopDone = true;\n"
            "  __hmsCheckDone();\n"
            "})();"
        )
        try:
            self._execute_js(wrapped)
            while not self._done_flag and time.monotonic() < deadline:
                QCoreApplication.processEvents()
                time.sleep(0.01)
        finally:
            self._batch_active = False

        if self._proxy is not None:
            ok = self._done_flag and self._last_error is None
            self._proxy.cleanup_open_batches(ok=ok)
        if not self._done_flag and self._last_error is None:
            self._last_error = "WebView2 Office.js script timed out"
        return OfficeJsExecutionResult(
            ok=self._last_error is None,
            logs=list(self._logs),
            synced_batches=self._batches,
            error=self._last_error,
        )

