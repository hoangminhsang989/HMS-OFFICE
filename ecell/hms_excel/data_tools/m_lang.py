"""Pure-Python Power Query Formula Language (M) lexer, AST parser, and evaluator.

Executes Excel-compatible ``let ... in ...`` scripts safely without ``eval`` or
``exec``, delegating file/network I/O through ``power_query`` connectors so all
SSRF, path, and cancellation guarantees remain enforced.
"""

from __future__ import annotations

import calendar
import datetime as dt
import math
import threading
from dataclasses import dataclass, field
from typing import Any, Callable

from hms_excel.data_tools.power_query import (
    TabularData,
    _auto_parse_scalar,
    _check_cancelled,
    _coerce_value,
    _dedupe_headers,
    _sort_key,
)

MAX_M_DEPTH = 64
MAX_M_RANGE_LEN = 100_000


class MRuntimeError(ValueError):
    """Error raised during Power Query M parsing or evaluation (catchable by ``try``)."""


@dataclass(frozen=True)
class MTypeRef:
    """Representation of a Power Query M type value such as ``Int64.Type`` or ``type text``."""

    name: str
    nullable: bool = False
    schema: tuple[tuple[str, "MTypeRef"], ...] = ()

    @property
    def canonical(self) -> str:
        low = self.name.strip().lower()
        mapping = {
            "int64": "int64",
            "int": "int64",
            "integer": "int64",
            "number": "number",
            "double": "number",
            "decimal": "number",
            "currency": "number",
            "single": "number",
            "text": "text",
            "string": "text",
            "logical": "logical",
            "bool": "logical",
            "boolean": "logical",
            "date": "date",
            "datetime": "datetime",
            "datetimezone": "datetime",
            "time": "time",
            "duration": "duration",
            "any": "any",
            "binary": "binary",
            "table": "table",
            "list": "list",
            "record": "record",
            "function": "function",
            "null": "null",
        }
        return mapping.get(low, low)


@dataclass(frozen=True)
class MFileBinary:
    """Binary content descriptor returned by ``File.Contents`` or ``Text.ToBinary``."""

    path: str | None = None
    data: bytes | None = None


@dataclass(frozen=True)
class MDuration:
    """Power Query M duration representation ``#duration(days, hours, minutes, seconds)``."""

    days: float
    hours: float
    minutes: float
    seconds: float

    @property
    def total_seconds(self) -> float:
        return (
            self.days * 86400.0
            + self.hours * 3600.0
            + self.minutes * 60.0
            + self.seconds
        )

    @property
    def total_days(self) -> float:
        return self.total_seconds / 86400.0


class MCallable:
    """Wrapper unifying M closures and M standard library functions."""

    def __init__(self, fn: Callable[..., Any], name: str = "<lambda>") -> None:
        self.fn = fn
        self.name = name

    def __call__(self, *args: Any) -> Any:
        return self.fn(*args)

    def __repr__(self) -> str:
        return f"<MFunction {self.name}>"


# ---------------------------------------------------------------------------
# AST Nodes
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class MLiteral:
    value: Any


@dataclass(frozen=True)
class MVar:
    name: str


@dataclass(frozen=True)
class MTypeNode:
    tref: MTypeRef


@dataclass(frozen=True)
class MLet:
    bindings: tuple[tuple[str, Any], ...]
    body: Any


@dataclass(frozen=True)
class MLambda:
    params: tuple[str, ...]
    body: Any


@dataclass(frozen=True)
class MIf:
    cond: Any
    then_expr: Any
    else_expr: Any


@dataclass(frozen=True)
class MTry:
    body: Any
    otherwise_expr: Any | None = None


@dataclass(frozen=True)
class MErrorExpr:
    message: Any


@dataclass(frozen=True)
class MList:
    items: tuple[Any, ...]


@dataclass(frozen=True)
class MRangeList:
    start: Any
    end: Any


@dataclass(frozen=True)
class MRecord:
    fields: tuple[tuple[str, Any], ...]


@dataclass(frozen=True)
class MUnaryOp:
    op: str
    operand: Any


@dataclass(frozen=True)
class MBinOp:
    op: str
    left: Any
    right: Any


@dataclass(frozen=True)
class MTypeCheck:
    op: str  # "is" | "as"
    expr: Any
    tref: MTypeRef


@dataclass(frozen=True)
class MCall:
    callee: Any
    args: tuple[Any, ...]


@dataclass(frozen=True)
class MFieldAccess:
    target: Any | None  # None -> shorthand [Col] meaning _[Col]
    field: str
    optional: bool = False


@dataclass(frozen=True)
class MProjectAccess:
    target: Any | None
    fields: tuple[tuple[str, bool], ...]
    optional: bool = False


@dataclass(frozen=True)
class MItemSelect:
    target: Any
    selector: Any
    optional: bool = False


# ---------------------------------------------------------------------------
# Lexer
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class Token:
    kind: str  # IDENT, QIDENT, STRING, NUMBER, OP, PUNCT, EOF
    value: Any
    pos: int


_TWO_CHAR_OPS = ("=>", "<=", ">=", "<>", "..")
_ONE_CHAR_OPS = set("+-*/&=<>\x3f")  # '+' '-' '*' '/' '&' '=' '<' '>' '?'
_PUNCT_CHARS = set("()[]{},;")


def tokenize_m(src: str) -> list[Token]:
    """Tokenize a Power Query M script into a flat token list."""
    tokens: list[Token] = []
    n = len(src)
    i = 0
    while i < n:
        ch = src[i]
        if ch.isspace():
            i += 1
            continue
        # Line comment //
        if ch == "/" and i + 1 < n and src[i + 1] == "/":
            i += 2
            while i < n and src[i] not in ("\r", "\n"):
                i += 1
            continue
        # Block comment /* ... */
        if ch == "/" and i + 1 < n and src[i + 1] == "*":
            end = src.find("*/", i + 2)
            if end == -1:
                raise MRuntimeError(f"Unclosed block comment at position {i}")
            i = end + 2
            continue
        # Quoted identifier #"..."
        if ch == "#" and i + 1 < n and src[i + 1] == '"':
            start = i
            i += 2
            buf: list[str] = []
            while i < n:
                c = src[i]
                if c == '"':
                    if i + 1 < n and src[i + 1] == '"':
                        buf.append('"')
                        i += 2
                        continue
                    i += 1
                    break
                buf.append(c)
                i += 1
            else:
                raise MRuntimeError(f"Unclosed quoted identifier at position {start}")
            tokens.append(Token("QIDENT", "".join(buf), start))
            continue
        # Hash keyword (#table, #date, #time, #datetime, #datetimezone, #duration, #sections, #shared)
        if ch == "#" and i + 1 < n and (src[i + 1].isalpha() or src[i + 1] == "_"):
            start = i
            i += 1
            while i < n and (src[i].isalnum() or src[i] == "_"):
                i += 1
            tokens.append(Token("IDENT", src[start:i], start))
            continue
        # String literal "..."
        if ch == '"':
            start = i
            i += 1
            sbuf: list[str] = []
            while i < n:
                c = src[i]
                if c == '"':
                    if i + 1 < n and src[i + 1] == '"':
                        sbuf.append('"')
                        i += 2
                        continue
                    i += 1
                    break
                sbuf.append(c)
                i += 1
            else:
                raise MRuntimeError(f"Unclosed string literal at position {start}")
            tokens.append(Token("STRING", "".join(sbuf), start))
            continue
        # Number literal (hex or decimal; stop before '..')
        if ch.isdigit() or (ch == "." and i + 1 < n and src[i + 1].isdigit() and not src.startswith("..", i)):
            start = i
            if src[i : i + 2].lower() == "0x":
                i += 2
                hex_start = i
                while i < n and src[i] in "0123456789abcdefABCDEF":
                    i += 1
                if i == hex_start:
                    raise MRuntimeError(f"Invalid hex literal at position {start}")
                tokens.append(Token("NUMBER", int(src[start:i], 16), start))
                continue
            is_float = False
            while i < n and src[i].isdigit():
                i += 1
            if i < n and src[i] == "." and not src.startswith("..", i):
                is_float = True
                i += 1
                while i < n and src[i].isdigit():
                    i += 1
            if i < n and src[i] in ("e", "E"):
                is_float = True
                i += 1
                if i < n and src[i] in ("+", "-"):
                    i += 1
                exp_start = i
                while i < n and src[i].isdigit():
                    i += 1
                if i == exp_start:
                    raise MRuntimeError(f"Invalid exponent in number at position {start}")
            raw_num = src[start:i]
            val: int | float = float(raw_num) if is_float else int(raw_num)
            tokens.append(Token("NUMBER", val, start))
            continue
        # Two-char operator
        if i + 1 < n and src[i : i + 2] in _TWO_CHAR_OPS:
            tokens.append(Token("OP", src[i : i + 2], i))
            i += 2
            continue
        # Identifier (including dot-qualified names like Table.SelectRows, Int64.Type)
        if ch.isalpha() or ch == "_":
            start = i
            i += 1
            while i < n:
                c = src[i]
                if c.isalnum() or c == "_":
                    i += 1
                elif c == "." and not src.startswith("..", i) and i + 1 < n and (src[i + 1].isalpha() or src[i + 1] == "_"):
                    i += 1
                else:
                    break
            tokens.append(Token("IDENT", src[start:i], start))
            continue
        if ch in _PUNCT_CHARS:
            tokens.append(Token("PUNCT", ch, i))
            i += 1
            continue
        if ch in _ONE_CHAR_OPS:
            tokens.append(Token("OP", ch, i))
            i += 1
            continue
        raise MRuntimeError(f"Unexpected character {ch!r} in M script at position {i}")
    tokens.append(Token("EOF", None, n))
    return tokens


# ---------------------------------------------------------------------------
# Recursive-Descent Parser
# ---------------------------------------------------------------------------


_M_SCALAR_TYPES = {
    "any",
    "binary",
    "date",
    "datetime",
    "datetimezone",
    "duration",
    "logical",
    "none",
    "null",
    "number",
    "text",
    "time",
    "list",
    "record",
    "function",
    "table",
}


class _MParser:
    def __init__(self, tokens: list[Token], src: str = "") -> None:
        self.tokens = tokens
        self.src = src
        self.pos = 0

    def cur(self) -> Token:
        return self.tokens[self.pos]

    def peek(self, offset: int = 1) -> Token:
        idx = self.pos + offset
        return self.tokens[idx] if idx < len(self.tokens) else self.tokens[-1]

    def at(self, kind: str, value: Any = None) -> bool:
        t = self.cur()
        if t.kind != kind:
            return False
        return True if value is None else t.value == value

    def at_kw(self, kw: str) -> bool:
        t = self.cur()
        return t.kind == "IDENT" and t.value == kw

    def consume(self, kind: str | None = None, value: Any = None) -> Token:
        t = self.cur()
        if kind is not None and t.kind != kind:
            raise MRuntimeError(f"Expected {kind} {value or ''}, got {t.kind}({t.value!r}) at pos {t.pos}")
        if value is not None and t.value != value:
            raise MRuntimeError(f"Expected {value!r}, got {t.value!r} at pos {t.pos}")
        self.pos += 1
        return t

    def match(self, kind: str, value: Any = None) -> Token | None:
        if self.at(kind, value):
            t = self.cur()
            self.pos += 1
            return t
        return None

    def match_kw(self, kw: str) -> bool:
        if self.at_kw(kw):
            self.pos += 1
            return True
        return False

    def parse_document(self) -> Any:
        # Handle optional Power Query `section Name; shared Q = ...;` wrappers gracefully
        if self.at_kw("section"):
            self.consume("IDENT", "section")
            self.consume()
            self.match("PUNCT", ";")
            bindings: list[tuple[str, Any]] = []
            while not self.at("EOF"):
                self.match_kw("shared")
                b_name = self._parse_binding_name()
                self.consume("OP", "=")
                b_expr = self.parse_expr()
                self.consume("PUNCT", ";")
                bindings.append((b_name, b_expr))
            if not bindings:
                raise MRuntimeError("Empty M section")
            if len(bindings) == 1:
                return bindings[0][1]
            return MLet(tuple(bindings), MVar(bindings[-1][0]))

        expr = self.parse_expr()
        self.match("PUNCT", ";")
        if not self.at("EOF"):
            t = self.cur()
            raise MRuntimeError(f"Unexpected trailing token {t.value!r} at pos {t.pos}")
        return expr

    def _parse_binding_name(self) -> str:
        t = self.cur()
        if t.kind in ("IDENT", "QIDENT"):
            self.pos += 1
            return str(t.value)
        raise MRuntimeError(f"Expected identifier, got {t.kind}({t.value!r}) at pos {t.pos}")

    def parse_type_expr(self, *, after_type_kw: bool = False) -> MTypeRef:
        if not after_type_kw:
            if not self.match_kw("type"):
                # Named type ref like Int64.Type, Text.Type, Number.Type
                t = self.consume("IDENT")
                raw = str(t.value)
                base = raw[:-5] if raw.lower().endswith(".type") else raw
                return MTypeRef(base)
        nullable = self.match_kw("nullable")
        if self.match_kw("table"):
            cols: list[tuple[str, MTypeRef]] = []
            if self.match("PUNCT", "["):
                if not self.at("PUNCT", "]"):
                    while True:
                        cname = self._parse_binding_name()
                        self.consume("OP", "=")
                        ctype = self.parse_type_expr(after_type_kw=self._next_starts_bare_type())
                        cols.append((cname, ctype))
                        if not self.match("PUNCT", ","):
                            break
                self.consume("PUNCT", "]")
            return MTypeRef("table", nullable=nullable, schema=tuple(cols))
        if self.match_kw("list"):
            if self.match("PUNCT", "{"):
                _ = self.parse_type_expr(after_type_kw=self._next_starts_bare_type())
                self.consume("PUNCT", "}")
            return MTypeRef("list", nullable=nullable)
        if self.match_kw("record"):
            if self.match("PUNCT", "["):
                depth = 1
                while depth > 0 and not self.at("EOF"):
                    if self.match("PUNCT", "["):
                        depth += 1
                    elif self.match("PUNCT", "]"):
                        depth -= 1
                    else:
                        self.pos += 1
            return MTypeRef("record", nullable=nullable)
        if self.match_kw("function"):
            if self.match("PUNCT", "("):
                depth = 1
                while depth > 0 and not self.at("EOF"):
                    if self.match("PUNCT", "("):
                        depth += 1
                    elif self.match("PUNCT", ")"):
                        depth -= 1
                    else:
                        self.pos += 1
            if self.match_kw("as"):
                _ = self.parse_type_expr(after_type_kw=self._next_starts_bare_type())
            return MTypeRef("function", nullable=nullable)
        t = self.consume("IDENT")
        raw = str(t.value)
        base = raw[:-5] if raw.lower().endswith(".type") else raw
        return MTypeRef(base, nullable=nullable)

    def _next_starts_bare_type(self) -> bool:
        t = self.cur()
        return t.kind == "IDENT" and (str(t.value) in _M_SCALAR_TYPES or str(t.value) == "nullable")

    def parse_expr(self) -> Any:
        if self.at_kw("let"):
            return self._parse_let()
        if self.at_kw("if"):
            return self._parse_if()
        if self.at_kw("try"):
            return self._parse_try()
        if self.at_kw("error"):
            self.consume("IDENT", "error")
            return MErrorExpr(self.parse_expr())
        if self.at_kw("each"):
            self.consume("IDENT", "each")
            return MLambda(("_",), self.parse_expr())
        if self.at("PUNCT", "("):
            if (lam := self._try_parse_lambda()) is not None:
                return lam
        return self._parse_or()

    def _parse_let(self) -> MLet:
        self.consume("IDENT", "let")
        bindings: list[tuple[str, Any]] = []
        while True:
            b_name = self._parse_binding_name()
            self.consume("OP", "=")
            b_expr = self.parse_expr()
            bindings.append((b_name, b_expr))
            if self.match("PUNCT", ","):
                # Tolerate trailing comma right before `in` cleanly
                if self.at_kw("in"):
                    break
                continue
            break
        self.consume("IDENT", "in")
        body = self.parse_expr()
        return MLet(tuple(bindings), body)

    def _parse_if(self) -> MIf:
        self.consume("IDENT", "if")
        cond = self.parse_expr()
        self.consume("IDENT", "then")
        then_expr = self.parse_expr()
        self.consume("IDENT", "else")
        else_expr = self.parse_expr()
        return MIf(cond, then_expr, else_expr)

    def _parse_try(self) -> MTry:
        self.consume("IDENT", "try")
        body = self.parse_expr()
        otherwise_expr = None
        if self.match_kw("otherwise"):
            otherwise_expr = self.parse_expr()
        return MTry(body, otherwise_expr)

    def _try_parse_lambda(self) -> MLambda | None:
        save = self.pos
        try:
            self.consume("PUNCT", "(")
            params: list[str] = []
            if not self.at("PUNCT", ")"):
                while True:
                    self.match_kw("optional")
                    if self.cur().kind not in ("IDENT", "QIDENT"):
                        self.pos = save
                        return None
                    params.append(self._parse_binding_name())
                    if self.match_kw("as"):
                        _ = self.parse_type_expr(after_type_kw=self._next_starts_bare_type())
                    if not self.match("PUNCT", ","):
                        break
            if not self.match("PUNCT", ")"):
                self.pos = save
                return None
            if self.match_kw("as"):
                _ = self.parse_type_expr(after_type_kw=self._next_starts_bare_type())
            if not self.match("OP", "=>"):
                self.pos = save
                return None
            body = self.parse_expr()
            return MLambda(tuple(params), body)
        except MRuntimeError:
            self.pos = save
            return None

    def _parse_or(self) -> Any:
        left = self._parse_and()
        while self.match_kw("or"):
            left = MBinOp("or", left, self._parse_and())
        return left

    def _parse_and(self) -> Any:
        left = self._parse_type_op()
        while self.match_kw("and"):
            left = MBinOp("and", left, self._parse_type_op())
        return left

    def _parse_type_op(self) -> Any:
        left = self._parse_eq()
        while self.at_kw("is") or self.at_kw("as"):
            op = str(self.consume("IDENT").value)
            tref = self.parse_type_expr(after_type_kw=self._next_starts_bare_type())
            left = MTypeCheck(op, left, tref)
        return left

    def _parse_eq(self) -> Any:
        left = self._parse_rel()
        while self.at("OP", "=") or self.at("OP", "<>"):
            op = str(self.consume("OP").value)
            left = MBinOp(op, left, self._parse_rel())
        return left

    def _parse_rel(self) -> Any:
        left = self._parse_add()
        while self.cur().kind == "OP" and self.cur().value in ("<", "<=", ">", ">="):
            op = str(self.consume("OP").value)
            left = MBinOp(op, left, self._parse_add())
        return left

    def _parse_add(self) -> Any:
        left = self._parse_mul()
        while self.cur().kind == "OP" and self.cur().value in ("+", "-", "&"):
            op = str(self.consume("OP").value)
            left = MBinOp(op, left, self._parse_mul())
        return left

    def _parse_mul(self) -> Any:
        left = self._parse_unary()
        while self.cur().kind == "OP" and self.cur().value in ("*", "/"):
            op = str(self.consume("OP").value)
            left = MBinOp(op, left, self._parse_unary())
        return left

    def _parse_unary(self) -> Any:
        if self.match_kw("not"):
            return MUnaryOp("not", self._parse_unary())
        if self.cur().kind == "OP" and self.cur().value in ("+", "-"):
            op = str(self.consume("OP").value)
            return MUnaryOp(op, self._parse_unary())
        return self._parse_postfix()

    def _parse_postfix(self) -> Any:
        expr = self._parse_primary()
        while True:
            if self.match("PUNCT", "("):
                args: list[Any] = []
                if not self.at("PUNCT", ")"):
                    while True:
                        args.append(self.parse_expr())
                        if not self.match("PUNCT", ","):
                            break
                self.consume("PUNCT", ")")
                expr = MCall(expr, tuple(args))
            elif self.at("PUNCT", "["):
                expr = self._parse_bracket_access(expr)
            elif self.match("PUNCT", "{"):
                sel = self.parse_expr()
                self.consume("PUNCT", "}")
                opt = bool(self.match("OP", "?"))
                expr = MItemSelect(expr, sel, optional=opt)
            else:
                break
        return expr

    def _parse_bracket_field_name(self, *, stop_at_eq: bool = False) -> str:
        t = self.cur()
        if t.kind == "QIDENT" and (
            (not stop_at_eq and self.peek().kind == "PUNCT" and self.peek().value == "]")
            or (stop_at_eq and self.peek().kind == "OP" and self.peek().value == "=")
        ):
            self.pos += 1
            return str(t.value)
        start_pos = t.pos
        parts: list[str] = []
        while not self.at("EOF"):
            c = self.cur()
            if c.kind == "PUNCT" and c.value == "]":
                break
            if stop_at_eq and c.kind == "OP" and c.value == "=":
                break
            parts.append(str(c.value))
            self.pos += 1
        if not parts:
            raise MRuntimeError(f"Empty field name at pos {t.pos}")
        if self.src:
            end_pos = self.cur().pos
            raw = self.src[start_pos:end_pos].strip()
            if raw:
                return raw
        return " ".join(parts)

    def _looks_like_record(self) -> bool:
        i = self.pos + 1
        while i < len(self.tokens):
            tok = self.tokens[i]
            if tok.kind == "OP" and tok.value == "=":
                return True
            if tok.kind in ("PUNCT", "EOF") and tok.value in ("]", ",", "[", "{", "}"):
                return False
            i += 1
        return False

    def _parse_bracket_access(self, target: Any | None) -> Any:
        self.consume("PUNCT", "[")
        if self.at("PUNCT", "["):
            proj: list[tuple[str, bool]] = []
            while True:
                self.consume("PUNCT", "[")
                fname = self._parse_bracket_field_name()
                self.consume("PUNCT", "]")
                fopt = bool(self.match("OP", "?"))
                proj.append((fname, fopt))
                if not self.match("PUNCT", ","):
                    break
            self.consume("PUNCT", "]")
            opt = bool(self.match("OP", "?"))
            return MProjectAccess(target, tuple(proj), optional=opt)
        fname = self._parse_bracket_field_name()
        self.consume("PUNCT", "]")
        opt = bool(self.match("OP", "?"))
        return MFieldAccess(target, fname, optional=opt)

    def _parse_primary(self) -> Any:
        t = self.cur()
        if t.kind == "NUMBER":
            self.pos += 1
            return MLiteral(t.value)
        if t.kind == "STRING":
            self.pos += 1
            return MLiteral(t.value)
        if t.kind == "IDENT":
            if t.value == "null":
                self.pos += 1
                return MLiteral(None)
            if t.value == "true":
                self.pos += 1
                return MLiteral(True)
            if t.value == "false":
                self.pos += 1
                return MLiteral(False)
            if t.value == "type":
                return MTypeNode(self.parse_type_expr())
            self.pos += 1
            return MVar(str(t.value))
        if t.kind == "QIDENT":
            self.pos += 1
            return MVar(str(t.value))
        if t.kind == "PUNCT" and t.value == "(":
            self.consume("PUNCT", "(")
            inner = self.parse_expr()
            self.consume("PUNCT", ")")
            return inner
        if t.kind == "PUNCT" and t.value == "{":
            return self._parse_list()
        if t.kind == "PUNCT" and t.value == "[":
            return self._parse_record_or_field_shorthand()
        raise MRuntimeError(f"Unexpected token {t.kind}({t.value!r}) at pos {t.pos}")

    def _parse_list(self) -> Any:
        self.consume("PUNCT", "{")
        if self.match("PUNCT", "}"):
            return MList(())
        first = self.parse_expr()
        if self.match("OP", ".."):
            end_expr = self.parse_expr()
            self.consume("PUNCT", "}")
            return MRangeList(first, end_expr)
        items = [first]
        while self.match("PUNCT", ","):
            if self.at("PUNCT", "}"):
                break
            items.append(self.parse_expr())
        self.consume("PUNCT", "}")
        return MList(tuple(items))

    def _parse_record_or_field_shorthand(self) -> Any:
        if self.peek().kind == "PUNCT" and self.peek().value == "]":
            self.consume("PUNCT", "[")
            self.consume("PUNCT", "]")
            return MRecord(())
        if self._looks_like_record():
            self.consume("PUNCT", "[")
            fields: list[tuple[str, Any]] = []
            while not self.at("PUNCT", "]"):
                fname = self._parse_bracket_field_name(stop_at_eq=True)
                self.consume("OP", "=")
                fval = self.parse_expr()
                fields.append((fname, fval))
                if not self.match("PUNCT", ","):
                    break
            self.consume("PUNCT", "]")
            return MRecord(tuple(fields))
        return self._parse_bracket_access(None)


def parse_m_ast(script: str) -> Any:
    """Parse an M formula script string into an AST."""
    return _MParser(tokenize_m(script), script).parse_document()


# ---------------------------------------------------------------------------
# AST Dependency & High-Level Step Extraction Helpers
# ---------------------------------------------------------------------------


def extract_m_dependencies(script: str, known_query_names: set[str]) -> list[str]:
    """Return ordered list of workbook query names referenced inside an M script."""
    if not known_query_names or not script.strip():
        return []
    try:
        ast_node = parse_m_ast(script)
    except MRuntimeError:
        return []

    known_low = {q.lower(): q for q in known_query_names}
    found: list[str] = []
    seen: set[str] = set()

    def _add(cand: str) -> None:
        canon = known_low.get(cand.lower())
        if canon and canon not in seen:
            seen.add(canon)
            found.append(canon)

    def _walk(node: Any, bound: set[str]) -> None:
        if isinstance(node, MVar):
            if node.name not in bound:
                _add(node.name)
        elif isinstance(node, MLet):
            inner_bound = set(bound)
            for bname, _ in node.bindings:
                inner_bound.add(bname)
            for _, bexpr in node.bindings:
                _walk(bexpr, inner_bound)
            _walk(node.body, inner_bound)
        elif isinstance(node, MLambda):
            _walk(node.body, bound | set(node.params))
        elif isinstance(node, MIf):
            _walk(node.cond, bound)
            _walk(node.then_expr, bound)
            _walk(node.else_expr, bound)
        elif isinstance(node, MTry):
            _walk(node.body, bound)
            if node.otherwise_expr is not None:
                _walk(node.otherwise_expr, bound)
        elif isinstance(node, MErrorExpr):
            _walk(node.message, bound)
        elif isinstance(node, MList):
            for it in node.items:
                _walk(it, bound)
        elif isinstance(node, MRangeList):
            _walk(node.start, bound)
            _walk(node.end, bound)
        elif isinstance(node, MRecord):
            for _, val in node.fields:
                _walk(val, bound)
        elif isinstance(node, MUnaryOp):
            _walk(node.operand, bound)
        elif isinstance(node, MBinOp):
            _walk(node.left, bound)
            _walk(node.right, bound)
        elif isinstance(node, MTypeCheck):
            _walk(node.expr, bound)
        elif isinstance(node, MCall):
            _walk(node.callee, bound)
            for a in node.args:
                _walk(a, bound)
        elif isinstance(node, MFieldAccess) and node.target is not None:
            _walk(node.target, bound)
        elif isinstance(node, MProjectAccess) and node.target is not None:
            _walk(node.target, bound)
        elif isinstance(node, MItemSelect):
            _walk(node.target, bound)
            # Detect Excel.CurrentWorkbook(){[Name="OtherQuery"]} references cleanly too
            if isinstance(node.selector, MRecord):
                for k, v in node.selector.fields:
                    if k.lower() == "name" and isinstance(v, MLiteral) and isinstance(v.value, str):
                        _add(v.value)
            _walk(node.selector, bound)

    _walk(ast_node, set())
    return found


def ast_literal_to_python(node: Any) -> tuple[bool, Any]:
    """Convert pure-literal M AST expressions (scalars, lists, records) to Python values."""
    if isinstance(node, MLiteral):
        return True, node.value
    if isinstance(node, MUnaryOp) and node.op == "-" and isinstance(node.operand, MLiteral) and isinstance(node.operand.value, (int, float)):
        return True, -node.operand.value
    if isinstance(node, MList):
        items = []
        for it in node.items:
            ok, val = ast_literal_to_python(it)
            if not ok:
                return False, None
            items.append(val)
        return True, items
    if isinstance(node, MRecord):
        rec: dict[str, Any] = {}
        for k, v in node.fields:
            ok, val = ast_literal_to_python(v)
            if not ok:
                return False, None
            rec[k] = val
        return True, rec
    if isinstance(node, MTypeNode):
        return True, node.tref.canonical
    if isinstance(node, MVar) and node.name.lower().endswith(".type"):
        return True, MTypeRef(node.name[:-5]).canonical
    return False, None


_M_IDENT_RE = None


def format_m_ident(name: str) -> str:
    """Format an M step/column identifier as bare ident or ``#\"...\"``."""
    global _M_IDENT_RE
    if _M_IDENT_RE is None:
        import re as _re

        _M_IDENT_RE = _re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")
    if _M_IDENT_RE.fullmatch(name):
        return name
    return '#"' + name.replace('"', '""') + '"'


def python_to_m_literal(val: Any) -> str:
    """Serialize a Python scalar/list/dict value as a valid Power Query M literal."""
    if val is None:
        return "null"
    if isinstance(val, bool):
        return "true" if val else "false"
    if isinstance(val, (int, float)):
        return repr(val)
    if isinstance(val, str):
        return '"' + val.replace('"', '""') + '"'
    if isinstance(val, list):
        return "{" + ", ".join(python_to_m_literal(x) for x in val) + "}"
    if isinstance(val, dict):
        return "[" + ", ".join(f"{format_m_ident(str(k))} = {python_to_m_literal(v)}" for k, v in val.items()) + "]"
    return '"' + str(val).replace('"', '""') + '"'


def ast_to_m_str(node: Any) -> str:
    """Render an M AST node back into valid Power Query M expression syntax."""
    if isinstance(node, MLiteral):
        return python_to_m_literal(node.value)
    if isinstance(node, MVar):
        return node.name if "." in node.name or node.name.startswith("#") else format_m_ident(node.name)
    if isinstance(node, MTypeNode):
        t = node.tref
        pfx = "type nullable " if t.nullable else "type "
        if t.schema:
            cols = ", ".join(f"{format_m_ident(c)} = {ct.name}" for c, ct in t.schema)
            return f"{pfx}table [{cols}]"
        return f"{pfx}{t.name}"
    if isinstance(node, MUnaryOp):
        op_txt = "not " if node.op == "not" else node.op
        return f"{op_txt}({ast_to_m_str(node.operand)})" if isinstance(node.operand, MBinOp) else f"{op_txt}{ast_to_m_str(node.operand)}"
    if isinstance(node, MBinOp):
        return f"({ast_to_m_str(node.left)} {node.op} {ast_to_m_str(node.right)})"
    if isinstance(node, MTypeCheck):
        return f"({ast_to_m_str(node.expr)} {node.op} {'type nullable ' if node.tref.nullable else 'type '}{node.tref.name})"
    if isinstance(node, MIf):
        return f"if {ast_to_m_str(node.cond)} then {ast_to_m_str(node.then_expr)} else {ast_to_m_str(node.else_expr)}"
    if isinstance(node, MTry):
        base = f"try {ast_to_m_str(node.body)}"
        return f"{base} otherwise {ast_to_m_str(node.otherwise_expr)}" if node.otherwise_expr is not None else base
    if isinstance(node, MErrorExpr):
        return f"error {ast_to_m_str(node.message)}"
    if isinstance(node, MList):
        return "{" + ", ".join(ast_to_m_str(x) for x in node.items) + "}"
    if isinstance(node, MRangeList):
        return f"{{{ast_to_m_str(node.start)}..{ast_to_m_str(node.end)}}}"
    if isinstance(node, MRecord):
        return "[" + ", ".join(f"{k} = {ast_to_m_str(v)}" for k, v in node.fields) + "]"
    if isinstance(node, MLambda):
        if node.params == ("_",):
            return f"each {ast_to_m_str(node.body)}"
        return "(" + ", ".join(format_m_ident(p) for p in node.params) + f") => {ast_to_m_str(node.body)}"
    if isinstance(node, MCall):
        return f"{ast_to_m_str(node.callee)}({', '.join(ast_to_m_str(a) for a in node.args)})"
    if isinstance(node, MFieldAccess):
        base = "" if node.target is None else ast_to_m_str(node.target)
        q = "?" if node.optional else ""
        return f"{base}[{node.field}]{q}"
    if isinstance(node, MProjectAccess):
        base = "" if node.target is None else ast_to_m_str(node.target)
        inner = ", ".join(f"[{f}]{'?' if fopt else ''}" for f, fopt in node.fields)
        q = "?" if node.optional else ""
        return f"{base}[{inner}]{q}"
    if isinstance(node, MItemSelect):
        q = "?" if node.optional else ""
        return f"{ast_to_m_str(node.target)}{{{ast_to_m_str(node.selector)}}}{q}"
    if isinstance(node, MLet):
        btxt = ", ".join(f"{format_m_ident(k)} = {ast_to_m_str(v)}" for k, v in node.bindings)
        return f"let {btxt} in {ast_to_m_str(node.body)}"
    return str(node)


# ---------------------------------------------------------------------------
# Comparison, Coercion & Builtin Library Helpers
# ---------------------------------------------------------------------------


def _parse_temporal_date(val: Any) -> dt.date | None:
    if isinstance(val, dt.datetime):
        return val.date()
    if isinstance(val, dt.date):
        return val
    if isinstance(val, str):
        s = val.strip()
        if len(s) >= 10:
            try:
                return dt.date.fromisoformat(s[:10])
            except ValueError:
                pass
        for fmt in ("%m/%d/%Y", "%d/%m/%Y", "%Y/%m/%d"):
            try:
                return dt.datetime.strptime(s[:10], fmt).date()
            except ValueError:
                continue
    return None


def _parse_temporal_datetime(val: Any) -> dt.datetime | None:
    if isinstance(val, dt.datetime):
        return val
    if isinstance(val, dt.date):
        return dt.datetime(val.year, val.month, val.day)
    if isinstance(val, str):
        s = val.strip().replace("Z", "")
        try:
            return dt.datetime.fromisoformat(s)
        except ValueError:
            d = _parse_temporal_date(s)
            if d is not None:
                return dt.datetime(d.year, d.month, d.day)
    return None


def _coerce_m_value(val: Any, target_type: Any) -> Any:
    if val is None or (isinstance(val, str) and val.strip() == ""):
        return None
    tname = target_type.canonical if isinstance(target_type, MTypeRef) else MTypeRef(str(target_type)).canonical
    if tname in ("int64", "number", "text", "logical", "date", "datetime", "any", "null"):
        try:
            return _coerce_value(val, tname)
        except ValueError as exc:
            raise MRuntimeError(str(exc)) from exc
    return val


def _m_eq(a: Any, b: Any) -> bool:
    if a is None or b is None:
        return a is None and b is None
    if isinstance(a, bool) or isinstance(b, bool):
        return isinstance(a, bool) and isinstance(b, bool) and a is b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return float(a) == float(b)
    if isinstance(a, (dt.date, dt.datetime)) or isinstance(b, (dt.date, dt.datetime)):
        da = _parse_temporal_datetime(a)
        db = _parse_temporal_datetime(b)
        if da is not None and db is not None:
            return da == db
    return a == b


def _m_cmp(a: Any, b: Any) -> int | None:
    if a is None or b is None:
        return None
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool) and not isinstance(b, bool):
        fa, fb = float(a), float(b)
        return -1 if fa < fb else (1 if fa > fb else 0)
    if isinstance(a, (dt.date, dt.datetime)) or isinstance(b, (dt.date, dt.datetime)):
        da = _parse_temporal_datetime(a)
        db = _parse_temporal_datetime(b)
        if da is not None and db is not None:
            return -1 if da < db else (1 if da > db else 0)
    if isinstance(a, str) and isinstance(b, str):
        return -1 if a < b else (1 if a > b else 0)
    # Permissive numeric fallback for CSV auto-typed mixtures
    if isinstance(a, (int, float)) and isinstance(b, str):
        try:
            fb = float(b)
            fa = float(a)
            return -1 if fa < fb else (1 if fa > fb else 0)
        except ValueError:
            pass
    if isinstance(a, str) and isinstance(b, (int, float)):
        try:
            fa = float(a)
            fb = float(b)
            return -1 if fa < fb else (1 if fa > fb else 0)
        except ValueError:
            pass
    raise MRuntimeError(f"Cannot compare values of types {type(a).__name__} and {type(b).__name__}")


def _m_norm_key(v: Any) -> Any:
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, (dt.date, dt.datetime)):
        return v.isoformat()
    if isinstance(v, bool):
        return ("bool", v)
    return v


def _m_is_type(val: Any, tref: MTypeRef) -> bool:
    can = tref.canonical
    if val is None:
        return tref.nullable or can in ("null", "any")
    if can == "any":
        return True
    if can == "int64":
        return isinstance(val, int) and not isinstance(val, bool)
    if can == "number":
        return isinstance(val, (int, float)) and not isinstance(val, bool)
    if can == "text":
        return isinstance(val, str)
    if can == "logical":
        return isinstance(val, bool)
    if can == "date":
        return isinstance(val, dt.date) or _parse_temporal_date(val) is not None
    if can == "datetime":
        return isinstance(val, dt.datetime) or _parse_temporal_datetime(val) is not None
    if can == "table":
        return isinstance(val, TabularData)
    if can == "list":
        return isinstance(val, list)
    if can == "record":
        return isinstance(val, dict)
    if can == "function":
        return isinstance(val, MCallable) or callable(val)
    return False


def _record_field(rec: dict[str, Any], field_name: str, *, optional: bool = False) -> Any:
    if field_name in rec:
        return rec[field_name]
    low = field_name.lower()
    for k, v in rec.items():
        if k.lower() == low:
            return v
    if optional:
        return None
    raise MRuntimeError(f"Field {field_name!r} not found in record")


def _unwrap_list_or_col(val: Any) -> list[Any]:
    if isinstance(val, list):
        return val
    if isinstance(val, TabularData):
        return [dict(zip(val.columns, r)) for r in val.rows]
    raise MRuntimeError(f"Expected list, got {type(val).__name__}")


def _to_number(v: Any) -> float:
    if v is None:
        return 0.0
    if isinstance(v, bool):
        return float(int(v))
    if isinstance(v, (int, float)):
        return float(v)
    return float(str(v).replace(",", "").strip())


def _norm_cols_arg(arg: Any) -> list[str]:
    if isinstance(arg, str):
        return [arg]
    if isinstance(arg, list):
        return [str(x) for x in arg]
    raise MRuntimeError(f"Expected column name or list of columns, got {type(arg).__name__}")


# ---------------------------------------------------------------------------
# Power Query M Standard Library + Evaluator Context
# ---------------------------------------------------------------------------


class _ScopeEnv:
    """Lexical parent-chain scope preserving lazy/recursive Power Query M let-bindings."""

    def __init__(
        self,
        parent: "_ScopeEnv | None" = None,
        *,
        eager: dict[str, Any] | None = None,
        lazy_bindings: dict[str, Any] | None = None,
        eval_fn: Callable[[Any, "_ScopeEnv", int], Any] | None = None,
    ) -> None:
        self.parent = parent
        self.eager: dict[str, Any] = eager or {}
        self.eager_low: dict[str, str] = {k.lower(): k for k in self.eager}
        self.lazy_bindings: dict[str, Any] = lazy_bindings or {}
        self.lazy_low: dict[str, str] = {k.lower(): k for k in self.lazy_bindings}
        self.lazy_cache: dict[str, Any] = {}
        self.evaluating: set[str] = set()
        self.eval_fn = eval_fn

    def lookup(self, name: str, depth: int = 0) -> tuple[bool, Any]:
        if name in self.eager:
            return True, self.eager[name]
        low = name.lower()
        if low in self.eager_low:
            return True, self.eager[self.eager_low[low]]
        canon = name if name in self.lazy_bindings else self.lazy_low.get(low)
        if canon is not None:
            if canon in self.lazy_cache:
                return True, self.lazy_cache[canon]
            if canon in self.evaluating:
                raise MRuntimeError(f"Cyclic M let-binding at {canon!r}")
            self.evaluating.add(canon)
            try:
                assert self.eval_fn is not None
                val = self.eval_fn(self.lazy_bindings[canon], self, depth + 1)
            finally:
                self.evaluating.remove(canon)
            self.lazy_cache[canon] = val
            return True, val
        if self.parent is not None:
            return self.parent.lookup(name, depth)
        return False, None

    def get(self, name: str, default: Any = None) -> Any:
        ok, val = self.lookup(name, 0)
        return val if ok else default


class _MEvaluator:
    def __init__(
        self,
        *,
        bridge: Any | None = None,
        resolve_query: Callable[[str], TabularData] | None = None,
        cancel_event: threading.Event | None = None,
        source_params: dict[str, Any] | None = None,
    ) -> None:
        self.bridge = bridge
        self.resolve_query = resolve_query
        self.cancel_event = cancel_event
        self.source_params = dict(source_params or {})
        self._call_depth = 0
        self.builtins = self._build_builtins()

    def eval_script(self, script: str) -> Any:
        ast_root = parse_m_ast(script)
        return self.eval_node(ast_root, _ScopeEnv(), depth=0)

    def eval_expression_with_row(self, expr: str, row_map: dict[str, Any]) -> Any:
        ast_node = parse_m_ast(expr)
        env = _ScopeEnv(eager={"_": dict(row_map)})
        return self.eval_node(ast_node, env, depth=0)

    def _call_m(self, fn: Any, args: list[Any], depth: int) -> Any:
        del depth
        _check_cancelled(self.cancel_event)
        self._call_depth += 1
        try:
            if self._call_depth > MAX_M_DEPTH:
                raise MRuntimeError("Maximum M call recursion depth exceeded")
            if isinstance(fn, MCallable):
                return fn(*args)
            if callable(fn):
                return fn(*args)
            raise MRuntimeError(f"Object is not callable in M: {fn!r}")
        finally:
            self._call_depth -= 1

    def eval_node(self, node: Any, raw_env: _ScopeEnv | dict[str, Any], *, depth: int) -> Any:
        _check_cancelled(self.cancel_event)
        if depth > MAX_M_DEPTH:
            raise MRuntimeError("Maximum M expression depth exceeded")
        env = raw_env if isinstance(raw_env, _ScopeEnv) else _ScopeEnv(eager=raw_env)

        if isinstance(node, MLiteral):
            return node.value
        if isinstance(node, MTypeNode):
            return node.tref
        if isinstance(node, MVar):
            found, bound_val = env.lookup(node.name, depth)
            if found:
                return bound_val
            if node.name in self.builtins:
                return self.builtins[node.name]
            low = node.name.lower()
            for k, v in self.builtins.items():
                if k.lower() == low:
                    return v
            if self.resolve_query is not None:
                try:
                    return self.resolve_query(node.name)
                except KeyError:
                    pass
            raise MRuntimeError(f"Unknown identifier in M expression: {node.name!r}")

        if isinstance(node, MLet):
            bindings_map = {k: v for k, v in node.bindings}
            child_env = _ScopeEnv(
                parent=env,
                lazy_bindings=bindings_map,
                eval_fn=lambda n, e, d: self.eval_node(n, e, depth=d),
            )
            for bname, _ in node.bindings:
                child_env.lookup(bname, depth)
            return self.eval_node(node.body, child_env, depth=depth + 1)

        if isinstance(node, MLambda):
            captured = env
            params = node.params
            body = node.body

            def _closure(*call_args: Any) -> Any:
                bound = {
                    pname: (call_args[idx] if idx < len(call_args) else None)
                    for idx, pname in enumerate(params)
                }
                call_env = _ScopeEnv(parent=captured, eager=bound)
                return self.eval_node(body, call_env, depth=0)

            return MCallable(_closure, name=f"({', '.join(params)}) => ...")

        if isinstance(node, MIf):
            cond = self.eval_node(node.cond, env, depth=depth + 1)
            if not isinstance(cond, bool):
                if cond is None:
                    raise MRuntimeError("Cannot convert null to logical in if condition")
                raise MRuntimeError(f"Condition must evaluate to logical, got {type(cond).__name__}")
            return self.eval_node(node.then_expr if cond else node.else_expr, env, depth=depth + 1)

        if isinstance(node, MTry):
            try:
                val = self.eval_node(node.body, env, depth=depth + 1)
                if node.otherwise_expr is not None:
                    return val
                return {"HasError": False, "Value": val}
            except (MRuntimeError, ValueError, KeyError, TypeError, IndexError, ZeroDivisionError, FileNotFoundError) as exc:
                if node.otherwise_expr is not None:
                    return self.eval_node(node.otherwise_expr, env, depth=depth + 1)
                return {"HasError": True, "Error": {"Reason": "Expression.Error", "Message": str(exc)}}

        if isinstance(node, MErrorExpr):
            msg = self.eval_node(node.message, env, depth=depth + 1)
            if isinstance(msg, dict) and "Message" in msg:
                raise MRuntimeError(str(msg["Message"]))
            raise MRuntimeError(str(msg))

        if isinstance(node, MList):
            return [self.eval_node(it, env, depth=depth + 1) for it in node.items]

        if isinstance(node, MRangeList):
            s = self.eval_node(node.start, env, depth=depth + 1)
            e = self.eval_node(node.end, env, depth=depth + 1)
            if isinstance(s, int) and not isinstance(s, bool) and isinstance(e, int) and not isinstance(e, bool):
                if e < s:
                    return []
                if e - s + 1 > MAX_M_RANGE_LEN:
                    raise MRuntimeError("M range list exceeds maximum allowed length")
                return list(range(s, e + 1))
            if isinstance(s, str) and isinstance(e, str) and len(s) == 1 and len(e) == 1:
                os_, oe_ = ord(s), ord(e)
                if oe_ < os_:
                    return []
                if oe_ - os_ + 1 > MAX_M_RANGE_LEN:
                    raise MRuntimeError("M character range exceeds maximum allowed length")
                return [chr(c) for c in range(os_, oe_ + 1)]
            raise MRuntimeError("Range operator '..' requires integers or single characters")

        if isinstance(node, MRecord):
            return {k: self.eval_node(v, env, depth=depth + 1) for k, v in node.fields}

        if isinstance(node, MUnaryOp):
            v = self.eval_node(node.operand, env, depth=depth + 1)
            if node.op == "not":
                if v is None:
                    return None
                return not bool(v)
            if node.op == "+":
                return None if v is None else +_to_number(v)
            if node.op == "-":
                if v is None:
                    return None
                return -v if isinstance(v, int) and not isinstance(v, bool) else -_to_number(v)

        if isinstance(node, MBinOp):
            if node.op == "and":
                lv = self.eval_node(node.left, env, depth=depth + 1)
                if lv is False:
                    return False
                rv = self.eval_node(node.right, env, depth=depth + 1)
                if lv is None or rv is None:
                    return False if (lv is False or rv is False) else None
                return bool(lv) and bool(rv)
            if node.op == "or":
                lv = self.eval_node(node.left, env, depth=depth + 1)
                if lv is True:
                    return True
                rv = self.eval_node(node.right, env, depth=depth + 1)
                if lv is None or rv is None:
                    return True if (lv is True or rv is True) else None
                return bool(lv) or bool(rv)

            lv = self.eval_node(node.left, env, depth=depth + 1)
            rv = self.eval_node(node.right, env, depth=depth + 1)
            if node.op == "=":
                return _m_eq(lv, rv)
            if node.op == "<>":
                return not _m_eq(lv, rv)
            if node.op in ("<", "<=", ">", ">="):
                c = _m_cmp(lv, rv)
                if c is None:
                    return None
                return {
                    "<": c < 0,
                    "<=": c <= 0,
                    ">": c > 0,
                    ">=": c >= 0,
                }[node.op]
            if node.op == "&":
                if isinstance(lv, list) and isinstance(rv, list):
                    return lv + rv
                if isinstance(lv, dict) and isinstance(rv, dict):
                    return {**lv, **rv}
                if isinstance(lv, TabularData) and isinstance(rv, TabularData):
                    return self._tbl_combine([lv, rv])
                if lv is None or rv is None:
                    return "" if (lv is None and rv is None) else f"{'' if lv is None else lv}{'' if rv is None else rv}"
                return f"{lv}{rv}"
            if node.op in ("+", "-", "*", "/"):
                if lv is None or rv is None:
                    return None
                if isinstance(lv, (dt.date, dt.datetime)) and isinstance(rv, MDuration):
                    delta = dt.timedelta(seconds=rv.total_seconds)
                    return lv + delta if node.op == "+" else (lv - delta if node.op == "-" else None)
                if node.op == "+":
                    return lv + rv if (isinstance(lv, (int, float)) and isinstance(rv, (int, float))) else _to_number(lv) + _to_number(rv)
                if node.op == "-":
                    return lv - rv if (isinstance(lv, (int, float)) and isinstance(rv, (int, float))) else _to_number(lv) - _to_number(rv)
                if node.op == "*":
                    return lv * rv if (isinstance(lv, (int, float)) and isinstance(rv, (int, float))) else _to_number(lv) * _to_number(rv)
                # '/'
                den = _to_number(rv)
                if den == 0.0:
                    raise ZeroDivisionError("Division by zero in M expression")
                return _to_number(lv) / den

        if isinstance(node, MTypeCheck):
            val = self.eval_node(node.expr, env, depth=depth + 1)
            if node.op == "is":
                return _m_is_type(val, node.tref)
            return _coerce_m_value(val, node.tref)

        if isinstance(node, MCall):
            callee = self.eval_node(node.callee, env, depth=depth + 1)
            args = [self.eval_node(a, env, depth=depth + 1) for a in node.args]
            return self._call_m(callee, args, depth=depth + 1)

        if isinstance(node, MFieldAccess):
            tgt = env.get("_") if node.target is None else self.eval_node(node.target, env, depth=depth + 1)
            if tgt is None:
                if node.optional:
                    return None
                raise MRuntimeError(f"Cannot access field [{node.field}] on null")
            if isinstance(tgt, dict):
                return _record_field(tgt, node.field, optional=node.optional)
            if isinstance(tgt, TabularData):
                try:
                    ci = tgt.col_index(node.field)
                except KeyError as exc:
                    if node.optional:
                        return None
                    raise MRuntimeError(str(exc)) from exc
                return [r[ci] for r in tgt.rows]
            raise MRuntimeError(f"Cannot index field [{node.field}] on {type(tgt).__name__}")

        if isinstance(node, MProjectAccess):
            tgt = env.get("_") if node.target is None else self.eval_node(node.target, env, depth=depth + 1)
            if not isinstance(tgt, dict):
                raise MRuntimeError("Record projection [[...]] requires a record")
            return {fname: _record_field(tgt, fname, optional=fopt or node.optional) for fname, fopt in node.fields}

        if isinstance(node, MItemSelect):
            tgt = self.eval_node(node.target, env, depth=depth + 1)
            sel = self.eval_node(node.selector, env, depth=depth + 1)
            return self._eval_item_select(tgt, sel, optional=node.optional)

        raise MRuntimeError(f"Unsupported M AST node: {type(node).__name__}")

    def _eval_item_select(self, tgt: Any, sel: Any, *, optional: bool) -> Any:
        if isinstance(tgt, _DynamicCurrentWorkbook):
            if isinstance(sel, dict):
                name = str(_record_field(sel, "Name", optional=False))
                return {"Name": name, "Content": tgt.lookup(name)}
            tbl = tgt.to_tabular()
            return self._eval_item_select(tbl, sel, optional=optional)

        if isinstance(tgt, list):
            if isinstance(sel, int) and not isinstance(sel, bool):
                if 0 <= sel < len(tgt):
                    return tgt[sel]
                if optional:
                    return None
                raise MRuntimeError(f"List index out of bounds: {sel}")
            if isinstance(sel, dict):
                for item in tgt:
                    if isinstance(item, dict) and all(_m_eq(_record_field(item, k, optional=True), v) for k, v in sel.items()):
                        return item
                if optional:
                    return None
                raise MRuntimeError(f"No matching record found for selector {sel!r}")

        if isinstance(tgt, TabularData):
            if isinstance(sel, int) and not isinstance(sel, bool):
                if 0 <= sel < len(tgt.rows):
                    return dict(zip(tgt.columns, tgt.rows[sel]))
                if optional:
                    return None
                raise MRuntimeError(f"Table row index out of bounds: {sel}")
            if isinstance(sel, dict):
                matches: list[dict[str, Any]] = []
                sel_idxs = [(tgt.col_index(k), v) for k, v in sel.items()]
                for row in tgt.rows:
                    if all(_m_eq(row[ci], v) for ci, v in sel_idxs):
                        matches.append(dict(zip(tgt.columns, row)))
                if len(matches) == 1:
                    return matches[0]
                if not matches:
                    if optional:
                        return None
                    raise MRuntimeError(f"Table key selector {sel!r} matched 0 rows")
                return matches[0]

        if optional:
            return None
        raise MRuntimeError(f"Cannot apply {{...}} selector on {type(tgt).__name__}")

    # -----------------------------------------------------------------------
    # Connector Builtins (delegated to hardened power_query connectors)
    # -----------------------------------------------------------------------

    def _m_file_contents(self, path: str) -> MFileBinary:
        return MFileBinary(path=str(path))

    def _m_csv_document(self, source: Any, columns: Any = None, delimiter: Any = None, extra_values: Any = None, encoding: Any = None) -> TabularData:
        from hms_excel.data_tools import power_query as pq

        enc = str(self.source_params.get("encoding", "auto"))
        delim = delimiter
        has_header = bool(self.source_params.get("has_header", False))
        # Parse options record passed as 2nd arg: Csv.Document(src, [Delimiter=",", Encoding=65001])
        if isinstance(columns, dict):
            opts = {k.lower(): v for k, v in columns.items()}
            if "delimiter" in opts and opts["delimiter"] is not None:
                delim = str(opts["delimiter"])
            if "encoding" in opts and opts["encoding"] is not None:
                enc_val = opts["encoding"]
                enc = "utf-8" if enc_val == 65001 else str(enc_val)
            columns_spec = opts.get("columns")
        else:
            columns_spec = columns
            if encoding is not None:
                enc = "utf-8" if encoding == 65001 else str(encoding)

        if isinstance(source, MFileBinary):
            if source.path is not None:
                tbl = pq.from_csv(source.path, delimiter=delim, encoding=enc, has_header=False)
            elif source.data is not None:
                text = pq._decode_bytes_smart(source.data, enc)
                tbl = pq.from_csv(text, delimiter=delim, encoding=enc, has_header=False, inline=True)
            else:
                tbl = TabularData(columns=[], rows=[])
        elif isinstance(source, str):
            tbl = pq.from_csv(source, delimiter=delim, encoding=enc, has_header=False, inline=True)
        else:
            raise MRuntimeError("Csv.Document expects File.Contents(...) or text/binary source")

        if isinstance(columns_spec, list) and columns_spec and len(columns_spec) == len(tbl.columns):
            tbl = TabularData(columns=_dedupe_headers(columns_spec), rows=tbl.rows)
        elif has_header and tbl.rows:
            tbl = TabularData(columns=_dedupe_headers(tbl.rows[0]), rows=tbl.rows[1:])
        return tbl

    def _m_json_document(self, source: Any) -> Any:
        from hms_excel.data_tools import power_query as pq

        if isinstance(source, MFileBinary) and source.path is not None:
            return pq.from_json(source.path, record_path=self.source_params.get("record_path"))
        if isinstance(source, MFileBinary) and source.data is not None:
            import json as _json

            obj = _json.loads(source.data.decode("utf-8"))
            if isinstance(obj, list):
                return pq._records_to_tabular(obj)
            if isinstance(obj, dict):
                return obj
            return obj
        raise MRuntimeError("Json.Document expects File.Contents(...) or Web.Contents(...)")

    def _m_web_page(self, source: Any) -> TabularData:
        from hms_excel.data_tools import power_query as pq

        if isinstance(source, MFileBinary) and source.path is not None:
            return pq.from_html_table(
                source.path,
                table_index=int(self.source_params.get("table_index", 0)),
                has_header=bool(self.source_params.get("has_header", True)),
            )
        raise MRuntimeError("Web.Page expects File.Contents(...)")

    def _m_excel_workbook(self, source: Any, use_headers: Any = None, delay_types: Any = None) -> TabularData:
        del delay_types
        from hms_excel.data_tools import power_query as pq
        from hms_excel_core import PyWorkbook
        from pathlib import Path

        if isinstance(source, MFileBinary) and source.path is not None:
            p = Path(source.path)
        elif isinstance(source, str):
            p = Path(source)
        else:
            raise MRuntimeError("Excel.Workbook expects File.Contents(path)")

        if not p.is_file():
            raise FileNotFoundError(f"Workbook file not found: {p}")

        password = self.source_params.get("password")
        wb = PyWorkbook.from_file(str(p), password=password)
        wb.recalculate()
        headers_flag = bool(use_headers) if use_headers is not None else False

        def _extract_rect(sheet_name: str, r0: int, c0: int, r1: int, c1: int) -> TabularData:
            raw_rows = [
                [pq._normalize_excel_cell(wb.get_cell_value(sheet_name, r, c)) for c in range(c0, c1 + 1)]
                for r in range(r0, r1 + 1)
            ]
            if not raw_rows:
                return TabularData(columns=[], rows=[])
            width = max((len(r) for r in raw_rows), default=0)
            norm = [[r[i] if i < len(r) else None for i in range(width)] for r in raw_rows]
            if headers_flag and norm:
                return TabularData(columns=_dedupe_headers(norm[0]), rows=norm[1:])
            return TabularData(columns=[f"Column{i + 1}" for i in range(width)], rows=norm)

        rows: list[list[Any]] = []
        for sh in wb.sheet_names():
            used = wb.used_range(sh)
            if used is None:
                data_tbl = TabularData(columns=[], rows=[])
            else:
                (ur0, uc0), (ur1, uc1) = used
                data_tbl = _extract_rect(sh, ur0, uc0, ur1, uc1)
            rows.append([sh, data_tbl, sh, "Sheet", False])

        for tbl_info in wb.list_tables(None):
            tname = str(tbl_info.get("name", ""))
            sh = str(tbl_info.get("sheet", ""))
            r0, c0, r1, c1 = (int(x) for x in tbl_info["range"])
            tot = int(tbl_info.get("totals_row_count", 0) or 0)
            if tot > 0 and r1 - tot >= r0:
                r1 -= tot
            # Excel tables inherently have header row on top
            raw_rows = [
                [pq._normalize_excel_cell(wb.get_cell_value(sh, r, c)) for c in range(c0, c1 + 1)]
                for r in range(r0, r1 + 1)
            ]
            t_data = (
                TabularData(columns=_dedupe_headers(raw_rows[0]), rows=raw_rows[1:])
                if raw_rows
                else TabularData(columns=[], rows=[])
            )
            rows.append([tname, t_data, tname, "Table", False])

        return TabularData(columns=["Name", "Data", "Item", "Kind", "Hidden"], rows=rows)

    def _m_excel_current_workbook(self) -> "_DynamicCurrentWorkbook":
        return _DynamicCurrentWorkbook(self.bridge, self.resolve_query, self.source_params.get("sheet"))

    def _m_web_contents(self, url: str, options: Any = None) -> TabularData:
        from hms_excel.data_tools import power_query as pq

        del options
        return pq.from_web(
            str(url),
            fmt=str(self.source_params.get("fmt", "auto")),
            table_index=int(self.source_params.get("table_index", 0)),
            allow_private_network=bool(self.source_params.get("allow_private_network", False)),
            lan_allowlist=self.source_params.get("lan_allowlist"),
            cancel_event=self.cancel_event,
        )

    def _m_rest_contents(self, url: str) -> TabularData:
        from hms_excel.data_tools import power_query as pq

        sp = self.source_params
        return pq.from_rest_api(
            str(url),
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
            cancel_event=self.cancel_event,
        )

    # -----------------------------------------------------------------------
    # Table.* Transformations
    # -----------------------------------------------------------------------

    def _tbl_promote_headers(self, tbl: TabularData, options: Any = None) -> TabularData:
        del options
        if not tbl.rows:
            return tbl.copy()
        return TabularData(columns=_dedupe_headers(tbl.rows[0]), rows=[list(r) for r in tbl.rows[1:]])

    def _tbl_demote_headers(self, tbl: TabularData) -> TabularData:
        cols = [f"Column{i + 1}" for i in range(len(tbl.columns))]
        return TabularData(columns=cols, rows=[list(tbl.columns)] + [list(r) for r in tbl.rows])

    def _tbl_transform_column_types(self, tbl: TabularData, pairs: list[Any], culture: Any = None) -> TabularData:
        del culture
        resolved: list[tuple[int, Any]] = []
        for item in pairs:
            cname = str(item[0])
            ctype = item[1]
            resolved.append((tbl.col_index(cname), ctype))
        out_rows: list[list[Any]] = []
        for r in tbl.rows:
            _check_cancelled(self.cancel_event)
            nr = list(r)
            for ci, ctype in resolved:
                nr[ci] = _coerce_m_value(nr[ci], ctype)
            out_rows.append(nr)
        return TabularData(columns=list(tbl.columns), rows=out_rows)

    def _tbl_select_rows(self, tbl: TabularData, cond_fn: Any) -> TabularData:
        out_rows: list[list[Any]] = []
        cols = tbl.columns
        for r in tbl.rows:
            _check_cancelled(self.cancel_event)
            rec = dict(zip(cols, r))
            if self._call_m(cond_fn, [rec], depth=1) is True:
                out_rows.append(list(r))
        return TabularData(columns=list(cols), rows=out_rows)

    def _tbl_add_column(self, tbl: TabularData, new_col: str, col_gen: Any, col_type: Any = None) -> TabularData:
        cols = _dedupe_headers(tbl.columns + [str(new_col)])
        out_rows: list[list[Any]] = []
        for r in tbl.rows:
            _check_cancelled(self.cancel_event)
            rec = dict(zip(tbl.columns, r))
            val = self._call_m(col_gen, [rec], depth=1)
            if col_type is not None:
                val = _coerce_m_value(val, col_type)
            out_rows.append(list(r) + [val])
        return TabularData(columns=cols, rows=out_rows)

    def _tbl_transform_columns(self, tbl: TabularData, ops: list[Any], default_tf: Any = None, missing_field: Any = None) -> TabularData:
        del default_tf
        ignore_missing = missing_field in (1, 2)  # MissingField.Ignore / UseNull
        resolved: list[tuple[int, Any, Any]] = []
        for op in ops:
            cname = str(op[0])
            fn = op[1]
            ctype = op[2] if len(op) > 2 else None
            try:
                ci = tbl.col_index(cname)
                resolved.append((ci, fn, ctype))
            except KeyError:
                if not ignore_missing:
                    raise
        out_rows: list[list[Any]] = []
        for r in tbl.rows:
            _check_cancelled(self.cancel_event)
            nr = list(r)
            for ci, fn, ctype in resolved:
                v = self._call_m(fn, [nr[ci]], depth=1)
                if ctype is not None:
                    v = _coerce_m_value(v, ctype)
                nr[ci] = v
            out_rows.append(nr)
        return TabularData(columns=list(tbl.columns), rows=out_rows)

    def _tbl_select_columns(self, tbl: TabularData, cols_arg: Any, missing_field: Any = None) -> TabularData:
        cols = _norm_cols_arg(cols_arg)
        ignore_missing = missing_field in (1, 2)
        idxs: list[int] = []
        out_cols: list[str] = []
        for c in cols:
            try:
                ci = tbl.col_index(c)
                idxs.append(ci)
                out_cols.append(tbl.columns[ci])
            except KeyError:
                if missing_field == 2:  # MissingField.UseNull
                    idxs.append(-1)
                    out_cols.append(c)
                elif not ignore_missing:
                    raise
        rows = [[r[i] if i >= 0 else None for i in idxs] for r in tbl.rows]
        return TabularData(columns=out_cols, rows=rows)

    def _tbl_remove_columns(self, tbl: TabularData, cols_arg: Any, missing_field: Any = None) -> TabularData:
        cols = _norm_cols_arg(cols_arg)
        ignore_missing = missing_field in (1, 2)
        drop: set[int] = set()
        for c in cols:
            try:
                drop.add(tbl.col_index(c))
            except KeyError:
                if not ignore_missing:
                    raise
        keep = [i for i in range(len(tbl.columns)) if i not in drop]
        return TabularData(columns=[tbl.columns[i] for i in keep], rows=[[r[i] for i in keep] for r in tbl.rows])

    def _tbl_rename_columns(self, tbl: TabularData, renames: list[Any], missing_field: Any = None) -> TabularData:
        ignore_missing = missing_field in (1, 2)
        cols = list(tbl.columns)
        for pair in renames:
            old_c, new_c = str(pair[0]), str(pair[1])
            try:
                ci = tbl.col_index(old_c)
                cols[ci] = new_c
            except KeyError:
                if not ignore_missing:
                    raise
        return TabularData(columns=_dedupe_headers(cols), rows=[list(r) for r in tbl.rows])

    def _tbl_reorder_columns(self, tbl: TabularData, col_order: list[Any], missing_field: Any = None) -> TabularData:
        ignore_missing = missing_field in (1, 2)
        idxs: list[int] = []
        seen: set[int] = set()
        for c in col_order:
            try:
                ci = tbl.col_index(str(c))
                if ci not in seen:
                    idxs.append(ci)
                    seen.add(ci)
            except KeyError:
                if not ignore_missing:
                    raise
        for i in range(len(tbl.columns)):
            if i not in seen:
                idxs.append(i)
        return TabularData(columns=[tbl.columns[i] for i in idxs], rows=[[r[i] for i in idxs] for r in tbl.rows])

    def _tbl_sort(self, tbl: TabularData, criteria: Any) -> TabularData:
        specs: list[tuple[str, bool]] = []
        if isinstance(criteria, str):
            specs.append((criteria, True))
        elif isinstance(criteria, list):
            for item in criteria:
                if isinstance(item, str):
                    specs.append((item, True))
                elif isinstance(item, list):
                    cname = str(item[0])
                    order = item[1] if len(item) > 1 else 0
                    asc = order != 1  # Order.Descending == 1
                    specs.append((cname, asc))
        out = [list(r) for r in tbl.rows]
        for cname, asc in reversed(specs):
            ci = tbl.col_index(cname)
            out.sort(key=lambda r: _sort_key(r[ci], ascending=asc))
        return TabularData(columns=list(tbl.columns), rows=out)

    def _tbl_distinct(self, tbl: TabularData, col_criteria: Any = None) -> TabularData:
        if col_criteria is None:
            key_idxs = list(range(len(tbl.columns)))
        else:
            key_idxs = [tbl.col_index(c) for c in _norm_cols_arg(col_criteria)]
        seen: set[tuple[Any, ...]] = set()
        out: list[list[Any]] = []
        for r in tbl.rows:
            k = tuple(_m_norm_key(r[i]) for i in key_idxs)
            if k not in seen:
                seen.add(k)
                out.append(list(r))
        return TabularData(columns=list(tbl.columns), rows=out)

    def _tbl_fill(self, tbl: TabularData, cols_arg: Any, *, down: bool) -> TabularData:
        idxs = [tbl.col_index(c) for c in _norm_cols_arg(cols_arg)]
        rows = [list(r) for r in tbl.rows]
        if not rows:
            return TabularData(columns=list(tbl.columns), rows=rows)
        indices = range(len(rows)) if down else range(len(rows) - 1, -1, -1)
        for ci in idxs:
            carry: Any = None
            has_carry = False
            for ri in indices:
                v = rows[ri][ci]
                if v is None or (isinstance(v, str) and v == ""):
                    if has_carry:
                        rows[ri][ci] = carry
                else:
                    carry = v
                    has_carry = True
        return TabularData(columns=list(tbl.columns), rows=rows)

    def _tbl_replace_value(self, tbl: TabularData, old_val: Any, new_val: Any, replacer: Any, cols_arg: Any) -> TabularData:
        idxs = [tbl.col_index(c) for c in _norm_cols_arg(cols_arg)]
        rows: list[list[Any]] = []
        for r in tbl.rows:
            _check_cancelled(self.cancel_event)
            nr = list(r)
            for ci in idxs:
                nr[ci] = self._call_m(replacer, [nr[ci], old_val, new_val], depth=1)
            rows.append(nr)
        return TabularData(columns=list(tbl.columns), rows=rows)

    def _tbl_split_column(self, tbl: TabularData, source_col: str, splitter: Any, cols_or_count: Any = None) -> TabularData:
        ci = tbl.col_index(str(source_col))
        split_rows: list[list[Any]] = []
        max_parts = 1
        for r in tbl.rows:
            parts = list(self._call_m(splitter, ["" if r[ci] is None else str(r[ci])], depth=1))
            parsed = [_auto_parse_scalar(x) if isinstance(x, str) else x for x in parts]
            max_parts = max(max_parts, len(parsed))
            split_rows.append(parsed)
        if isinstance(cols_or_count, int) and not isinstance(cols_or_count, bool):
            max_parts = max(max_parts, cols_or_count)
            explicit_names: list[str] = []
        elif isinstance(cols_or_count, list):
            explicit_names = [str(x) for x in cols_or_count]
            max_parts = max(max_parts, len(explicit_names))
        else:
            explicit_names = []
        base = tbl.columns[ci]
        new_names = [explicit_names[i] if i < len(explicit_names) else f"{base}.{i + 1}" for i in range(max_parts)]
        cols = _dedupe_headers(tbl.columns[:ci] + new_names + tbl.columns[ci + 1 :])
        rows = [r[:ci] + sp[:max_parts] + [None] * max(0, max_parts - len(sp)) + r[ci + 1 :] for r, sp in zip(tbl.rows, split_rows)]
        return TabularData(columns=cols, rows=rows)

    def _tbl_combine_columns(self, tbl: TabularData, source_cols: Any, combiner: Any, new_col: str) -> TabularData:
        idxs = [tbl.col_index(c) for c in _norm_cols_arg(source_cols)]
        drop = set(idxs)
        insert_at = min(idxs) if idxs else len(tbl.columns)
        new_cols: list[str] = []
        inserted = False
        for i, c in enumerate(tbl.columns):
            if i == insert_at and not inserted:
                new_cols.append(str(new_col))
                inserted = True
            if i not in drop:
                new_cols.append(c)
        if not inserted:
            new_cols.append(str(new_col))
        new_cols = _dedupe_headers(new_cols)
        out_rows: list[list[Any]] = []
        for r in tbl.rows:
            merged = self._call_m(combiner, [[r[i] for i in idxs]], depth=1)
            nr: list[Any] = []
            did = False
            for i, val in enumerate(r):
                if i == insert_at and not did:
                    nr.append(merged)
                    did = True
                if i not in drop:
                    nr.append(val)
            if not did:
                nr.append(merged)
            out_rows.append(nr)
        return TabularData(columns=new_cols, rows=out_rows)

    def _join_rows(
        self,
        left_tbl: TabularData,
        left_keys: Any,
        right_tbl: TabularData,
        right_keys: Any,
        join_kind: Any = 1,
    ) -> tuple[list[tuple[list[Any], list[list[Any]]]], list[list[Any]]]:
        lcols = _norm_cols_arg(left_keys)
        rcols = _norm_cols_arg(right_keys)
        if len(lcols) != len(rcols):
            raise MRuntimeError("Join key column lists must have the same length")
        l_idxs = [left_tbl.col_index(c) for c in lcols]
        r_idxs = [right_tbl.col_index(c) for c in rcols]
        kind = int(join_kind) if join_kind is not None else 1  # JoinKind.LeftOuter == 1

        r_map: dict[tuple[Any, ...], list[tuple[int, list[Any]]]] = {}
        for ri, rr in enumerate(right_tbl.rows):
            kt = tuple(_m_norm_key(rr[i]) for i in r_idxs)
            r_map.setdefault(kt, []).append((ri, rr))

        matched_r: set[int] = set()
        paired: list[tuple[list[Any], list[list[Any]]]] = []

        for lr in left_tbl.rows:
            _check_cancelled(self.cancel_event)
            kt = tuple(_m_norm_key(lr[i]) for i in l_idxs)
            hits = r_map.get(kt, [])
            if hits:
                for ri, _ in hits:
                    matched_r.add(ri)
                if kind in (0, 1, 2, 3):  # Inner / LeftOuter / RightOuter / FullOuter
                    paired.append((list(lr), [list(rr) for _, rr in hits]))
            elif kind in (1, 3, 4):  # LeftOuter / FullOuter / LeftAnti
                paired.append((list(lr), []))

        extra_right: list[list[Any]] = []
        if kind in (2, 3, 5):  # RightOuter / FullOuter / RightAnti
            for ri, rr in enumerate(right_tbl.rows):
                if ri not in matched_r:
                    extra_right.append(list(rr))
        return paired, extra_right

    def _tbl_nested_join(
        self,
        left_tbl: TabularData,
        left_keys: Any,
        right_tbl: TabularData,
        right_keys: Any,
        new_col: str,
        join_kind: Any = 1,
    ) -> TabularData:
        paired, extra_right = self._join_rows(left_tbl, left_keys, right_tbl, right_keys, join_kind)
        out_cols = _dedupe_headers(left_tbl.columns + [str(new_col)])
        out_rows: list[list[Any]] = []
        for lr, rmatches in paired:
            sub = TabularData(columns=list(right_tbl.columns), rows=rmatches)
            out_rows.append(lr + [sub])
        empty_left = [None] * len(left_tbl.columns)
        for rr in extra_right:
            sub = TabularData(columns=list(right_tbl.columns), rows=[rr])
            out_rows.append(empty_left + [sub])
        return TabularData(columns=out_cols, rows=out_rows)

    def _tbl_expand_table_column(
        self,
        tbl: TabularData,
        col_name: str,
        expand_cols: Any,
        new_names: Any = None,
    ) -> TabularData:
        ci = tbl.col_index(str(col_name))
        src_names = _norm_cols_arg(expand_cols)
        out_names = _norm_cols_arg(new_names) if new_names is not None else src_names
        if len(out_names) != len(src_names):
            raise MRuntimeError("Table.ExpandTableColumn newColumnNames length mismatch")
        cols = _dedupe_headers(tbl.columns[:ci] + out_names + tbl.columns[ci + 1 :])
        out_rows: list[list[Any]] = []
        for r in tbl.rows:
            _check_cancelled(self.cancel_event)
            nested = r[ci]
            if isinstance(nested, TabularData) and nested.rows:
                n_idxs = []
                for sc in src_names:
                    try:
                        n_idxs.append(nested.col_index(sc))
                    except KeyError:
                        n_idxs.append(-1)
                for nr in nested.rows:
                    exp_vals = [nr[ni] if ni >= 0 else None for ni in n_idxs]
                    out_rows.append(r[:ci] + exp_vals + r[ci + 1 :])
            else:
                out_rows.append(r[:ci] + [None] * len(src_names) + r[ci + 1 :])
        return TabularData(columns=cols, rows=out_rows)

    def _tbl_join(
        self,
        left_tbl: TabularData,
        left_keys: Any,
        right_tbl: TabularData,
        right_keys: Any,
        join_kind: Any = 1,
    ) -> TabularData:
        paired, extra_right = self._join_rows(left_tbl, left_keys, right_tbl, right_keys, join_kind)
        out_cols = _dedupe_headers(left_tbl.columns + right_tbl.columns)
        empty_right = [None] * len(right_tbl.columns)
        empty_left = [None] * len(left_tbl.columns)
        out_rows: list[list[Any]] = []
        for lr, rmatches in paired:
            if rmatches:
                for rr in rmatches:
                    out_rows.append(lr + rr)
            else:
                out_rows.append(lr + empty_right)
        for rr in extra_right:
            out_rows.append(empty_left + rr)
        return TabularData(columns=out_cols, rows=out_rows)

    def _tbl_combine(self, tables: list[Any], columns: Any = None) -> TabularData:
        tbls = [t for t in tables if isinstance(t, TabularData)]
        if not tbls:
            return TabularData(columns=[], rows=[])
        if columns is not None:
            merged_cols = _norm_cols_arg(columns)
        else:
            merged_cols = []
            seen: set[str] = set()
            for t in tbls:
                for c in t.columns:
                    if c not in seen:
                        seen.add(c)
                        merged_cols.append(c)
        out_rows: list[list[Any]] = []
        for t in tbls:
            pos = {c: i for i, c in enumerate(t.columns)}
            for r in t.rows:
                out_rows.append([r[pos[c]] if c in pos else None for c in merged_cols])
        return TabularData(columns=merged_cols, rows=out_rows)

    def _tbl_group(self, tbl: TabularData, key_arg: Any, aggs: list[Any], group_kind: Any = 0) -> TabularData:
        keys = _norm_cols_arg(key_arg)
        key_idxs = [tbl.col_index(k) for k in keys]
        local_mode = group_kind == 1  # GroupKind.Local == 1
        groups: list[tuple[list[Any], list[list[Any]]]] = []
        buckets: dict[tuple[Any, ...], int] = {}

        for r in tbl.rows:
            _check_cancelled(self.cancel_event)
            kt = tuple(_m_norm_key(r[i]) for i in key_idxs)
            raw_k = [r[i] for i in key_idxs]
            if local_mode:
                if groups and tuple(_m_norm_key(v) for v in groups[-1][0]) == kt:
                    groups[-1][1].append(list(r))
                else:
                    groups.append((raw_k, [list(r)]))
            else:
                if kt not in buckets:
                    buckets[kt] = len(groups)
                    groups.append((raw_k, []))
                groups[buckets[kt]][1].append(list(r))

        agg_names = [str(a[0]) for a in aggs]
        out_cols = _dedupe_headers([tbl.columns[i] for i in key_idxs] + agg_names)
        out_rows: list[list[Any]] = []
        for raw_k, grp_rows in groups:
            sub_tbl = TabularData(columns=list(tbl.columns), rows=grp_rows)
            row_out = list(raw_k)
            for agg in aggs:
                fn = agg[1]
                ctype = agg[2] if len(agg) > 2 else None
                val = self._call_m(fn, [sub_tbl], depth=1)
                if ctype is not None:
                    val = _coerce_m_value(val, ctype)
                row_out.append(val)
            out_rows.append(row_out)
        return TabularData(columns=out_cols, rows=out_rows)

    def _tbl_pivot(
        self,
        tbl: TabularData,
        pivot_values: list[Any],
        attr_col: str,
        val_col: str,
        agg_fn: Any = None,
    ) -> TabularData:
        ai = tbl.col_index(str(attr_col))
        vi = tbl.col_index(str(val_col))
        id_idxs = [i for i in range(len(tbl.columns)) if i not in (ai, vi)]
        piv_keys = list(dict.fromkeys(str(v) for v in pivot_values if v is not None))

        buckets: dict[tuple[Any, ...], tuple[list[Any], dict[str, list[Any]]]] = {}
        for r in tbl.rows:
            _check_cancelled(self.cancel_event)
            kt = tuple(_m_norm_key(r[i]) for i in id_idxs)
            if kt not in buckets:
                buckets[kt] = ([r[i] for i in id_idxs], {})
            if r[ai] is not None:
                buckets[kt][1].setdefault(str(r[ai]), []).append(r[vi])

        out_cols = _dedupe_headers([tbl.columns[i] for i in id_idxs] + piv_keys)
        out_rows: list[list[Any]] = []
        for id_vals, pmap in buckets.values():
            row_out = list(id_vals)
            for pk in piv_keys:
                vals = [x for x in pmap.get(pk, []) if x is not None]
                if not vals:
                    row_out.append(None)
                elif agg_fn is not None:
                    row_out.append(self._call_m(agg_fn, [vals], depth=1))
                elif len(vals) == 1:
                    row_out.append(vals[0])
                else:
                    raise MRuntimeError(f"Multiple values encountered for pivot column {pk!r} without aggregation function")
            out_rows.append(row_out)
        return TabularData(columns=out_cols, rows=out_rows)

    def _tbl_unpivot(
        self,
        tbl: TabularData,
        cols_arg: Any,
        attr_col: str,
        val_col: str,
        *,
        other: bool,
    ) -> TabularData:
        sel_idxs = [tbl.col_index(c) for c in _norm_cols_arg(cols_arg)]
        sel_set = set(sel_idxs)
        if other:
            id_idxs = sel_idxs
            unpiv_idxs = [i for i in range(len(tbl.columns)) if i not in sel_set]
        else:
            unpiv_idxs = sel_idxs
            id_idxs = [i for i in range(len(tbl.columns)) if i not in sel_set]
        out_cols = _dedupe_headers([tbl.columns[i] for i in id_idxs] + [str(attr_col), str(val_col)])
        out_rows: list[list[Any]] = []
        for r in tbl.rows:
            prefix = [r[i] for i in id_idxs]
            for ui in unpiv_idxs:
                if r[ui] is not None:
                    out_rows.append(prefix + [tbl.columns[ui], r[ui]])
        return TabularData(columns=out_cols, rows=out_rows)

    def _tbl_hash_table(self, cols_or_type: Any, rows: list[Any]) -> TabularData:
        schema: tuple[tuple[str, MTypeRef], ...] = ()
        if isinstance(cols_or_type, MTypeRef) and cols_or_type.schema:
            col_names = [c for c, _ in cols_or_type.schema]
            schema = cols_or_type.schema
        elif isinstance(cols_or_type, list):
            col_names = _dedupe_headers(cols_or_type)
        else:
            raise MRuntimeError("#table requires column list or table type schema")
        norm_rows: list[list[Any]] = []
        width = len(col_names)
        for r in rows:
            vals = list(r)
            padded = vals[:width] + [None] * max(0, width - len(vals))
            if schema:
                padded = [_coerce_m_value(padded[i], schema[i][1]) for i in range(width)]
            norm_rows.append(padded)
        return TabularData(columns=col_names, rows=norm_rows)

    def _tbl_from_records(self, records: list[Any], cols_arg: Any = None) -> TabularData:
        recs = _unwrap_list_or_col(records)
        if cols_arg is not None:
            cols = _norm_cols_arg(cols_arg)
        else:
            cols = []
            seen: set[str] = set()
            for r in recs:
                if isinstance(r, dict):
                    for k in r:
                        if k not in seen:
                            seen.add(k)
                            cols.append(k)
        rows = [[_record_field(r, c, optional=True) if isinstance(r, dict) else None for c in cols] for r in recs]
        return TabularData(columns=_dedupe_headers(cols), rows=rows)

    # -----------------------------------------------------------------------
    # Builtin Function & Constant Registry
    # -----------------------------------------------------------------------

    def _build_builtins(self) -> dict[str, Any]:
        from hms_excel.data_tools import power_query as pq

        def _ci_cmp(comp: Any) -> bool:
            return comp == 1  # Comparer.OrdinalIgnoreCase

        def _splitter_delim(delim: str, quote_style: Any = None) -> MCallable:
            del quote_style
            d = str(delim)
            return MCallable(lambda text: str(text).split(d) if d else list(str(text)), "Splitter.SplitTextByDelimiter")

        def _combiner_delim(delim: str, quote_style: Any = None) -> MCallable:
            del quote_style
            d = str(delim)
            return MCallable(lambda vals: d.join("" if v is None else str(v) for v in vals), "Combiner.CombineTextByDelimiter")

        def _replacer_text(val: Any, old: Any, new: Any) -> Any:
            if val is None:
                return None
            return str(val).replace("" if old is None else str(old), "" if new is None else str(new))

        def _replacer_value(val: Any, old: Any, new: Any) -> Any:
            return new if _m_eq(val, old) else val

        def _date_part(val: Any, getter: Callable[[dt.datetime], Any]) -> Any:
            if val is None:
                return None
            d = _parse_temporal_datetime(val)
            if d is None:
                raise MRuntimeError(f"Cannot convert {val!r} to date/datetime")
            return getter(d)

        def _add_months(d: dt.datetime, months: int) -> dt.date:
            m0 = d.year * 12 + (d.month - 1) + int(months)
            ny, nm = divmod(m0, 12)
            nm += 1
            nd = min(d.day, calendar.monthrange(ny, nm)[1])
            return dt.date(ny, nm, nd)

        reg: dict[str, Any] = {
            # Constants & Enum values
            "Order.Ascending": 0,
            "Order.Descending": 1,
            "JoinKind.Inner": 0,
            "JoinKind.LeftOuter": 1,
            "JoinKind.RightOuter": 2,
            "JoinKind.FullOuter": 3,
            "JoinKind.LeftAnti": 4,
            "JoinKind.RightAnti": 5,
            "MissingField.Error": 0,
            "MissingField.Ignore": 1,
            "MissingField.UseNull": 2,
            "GroupKind.Global": 0,
            "GroupKind.Local": 1,
            "QuoteStyle.None": 0,
            "QuoteStyle.Csv": 1,
            "Comparer.Ordinal": 0,
            "Comparer.OrdinalIgnoreCase": 1,
            "Occurrence.First": 0,
            "Occurrence.All": 1,
            "Int64.Type": MTypeRef("int64"),
            "Double.Type": MTypeRef("number"),
            "Decimal.Type": MTypeRef("number"),
            "Currency.Type": MTypeRef("number"),
            "Number.Type": MTypeRef("number"),
            "Text.Type": MTypeRef("text"),
            "Logical.Type": MTypeRef("logical"),
            "Date.Type": MTypeRef("date"),
            "DateTime.Type": MTypeRef("datetime"),
            "DateTimeZone.Type": MTypeRef("datetime"),
            "Time.Type": MTypeRef("time"),
            "Duration.Type": MTypeRef("duration"),
            "Binary.Type": MTypeRef("binary"),
            "Any.Type": MTypeRef("any"),

            # Replacer / Splitter / Combiner
            "Replacer.ReplaceText": MCallable(_replacer_text, "Replacer.ReplaceText"),
            "Replacer.ReplaceValue": MCallable(_replacer_value, "Replacer.ReplaceValue"),
            "Splitter.SplitTextByDelimiter": MCallable(_splitter_delim, "Splitter.SplitTextByDelimiter"),
            "Combiner.CombineTextByDelimiter": MCallable(_combiner_delim, "Combiner.CombineTextByDelimiter"),

            # Temporal & table literal constructors
            "#date": MCallable(lambda y, m, d: dt.date(int(y), int(m), int(d)), "#date"),
            "#time": MCallable(lambda h, m, s: dt.time(int(h), int(m), int(float(s))), "#time"),
            "#datetime": MCallable(
                lambda y, m, d, hh=0, mm=0, ss=0: dt.datetime(int(y), int(m), int(d), int(hh), int(mm), int(float(ss))),
                "#datetime",
            ),
            "#duration": MCallable(
                lambda d, h, m, s: MDuration(float(d), float(h), float(m), float(s)),
                "#duration",
            ),
            "#table": MCallable(self._tbl_hash_table, "#table"),

            # Connectors & Data sources
            "File.Contents": MCallable(self._m_file_contents, "File.Contents"),
            "Text.ToBinary": MCallable(lambda s, enc=65001: MFileBinary(data=str(s).encode("utf-8")), "Text.ToBinary"),
            "Text.FromBinary": MCallable(
                lambda b, enc=65001: b.data.decode("utf-8") if isinstance(b, MFileBinary) and b.data is not None else "",
                "Text.FromBinary",
            ),
            "Csv.Document": MCallable(self._m_csv_document, "Csv.Document"),
            "Json.Document": MCallable(self._m_json_document, "Json.Document"),
            "Web.Page": MCallable(self._m_web_page, "Web.Page"),
            "Sqlite.Query": MCallable(lambda db, sql: pq.from_sqlite(str(db), str(sql)), "Sqlite.Query"),
            "Folder.Files": MCallable(
                lambda dp: pq.from_folder(str(dp), glob_pattern=str(self.source_params.get("glob_pattern", "*"))),
                "Folder.Files",
            ),
            "Folder.Combine": MCallable(
                lambda dp, gp="*": pq.combine_folder(str(dp), glob_pattern=str(gp)),
                "Folder.Combine",
            ),
            "Excel.Workbook": MCallable(self._m_excel_workbook, "Excel.Workbook"),
            "Excel.CurrentWorkbook": MCallable(self._m_excel_current_workbook, "Excel.CurrentWorkbook"),
            "Web.Contents": MCallable(self._m_web_contents, "Web.Contents"),
            "Rest.Contents": MCallable(self._m_rest_contents, "Rest.Contents"),
            "Odbc.Query": MCallable(
                lambda conn, sql: pq.from_odbc(
                    str(conn),
                    str(sql),
                    dsn=self.source_params.get("dsn"),
                    username=self.source_params.get("username"),
                    password=self.source_params.get("password"),
                ),
                "Odbc.Query",
            ),

            # Table.*
            "Table.PromoteHeaders": MCallable(self._tbl_promote_headers, "Table.PromoteHeaders"),
            "Table.DemoteHeaders": MCallable(self._tbl_demote_headers, "Table.DemoteHeaders"),
            "Table.TransformColumnTypes": MCallable(self._tbl_transform_column_types, "Table.TransformColumnTypes"),
            "Table.SelectRows": MCallable(self._tbl_select_rows, "Table.SelectRows"),
            "Table.AddColumn": MCallable(self._tbl_add_column, "Table.AddColumn"),
            "Table.TransformColumns": MCallable(self._tbl_transform_columns, "Table.TransformColumns"),
            "Table.SelectColumns": MCallable(self._tbl_select_columns, "Table.SelectColumns"),
            "Table.RemoveColumns": MCallable(self._tbl_remove_columns, "Table.RemoveColumns"),
            "Table.RenameColumns": MCallable(self._tbl_rename_columns, "Table.RenameColumns"),
            "Table.ReorderColumns": MCallable(self._tbl_reorder_columns, "Table.ReorderColumns"),
            "Table.Sort": MCallable(self._tbl_sort, "Table.Sort"),
            "Table.Distinct": MCallable(self._tbl_distinct, "Table.Distinct"),
            "Table.FirstN": MCallable(
                lambda t, n: TabularData(columns=list(t.columns), rows=[list(r) for r in t.rows[: int(n)]]),
                "Table.FirstN",
            ),
            "Table.LastN": MCallable(
                lambda t, n: TabularData(columns=list(t.columns), rows=[list(r) for r in t.rows[-int(n) :] if int(n) > 0]),
                "Table.LastN",
            ),
            "Table.Skip": MCallable(
                lambda t, n: TabularData(columns=list(t.columns), rows=[list(r) for r in t.rows[int(n) :]]),
                "Table.Skip",
            ),
            "Table.RowCount": MCallable(lambda t: len(t.rows), "Table.RowCount"),
            "Table.ColumnCount": MCallable(lambda t: len(t.columns), "Table.ColumnCount"),
            "Table.ColumnNames": MCallable(lambda t: list(t.columns), "Table.ColumnNames"),
            "Table.Column": MCallable(lambda t, c: [r[t.col_index(str(c))] for r in t.rows], "Table.Column"),
            "Table.ToRecords": MCallable(lambda t: [dict(zip(t.columns, r)) for r in t.rows], "Table.ToRecords"),
            "Table.FromRecords": MCallable(self._tbl_from_records, "Table.FromRecords"),
            "Table.FromRows": MCallable(
                lambda rows, cols=None: TabularData(
                    columns=_dedupe_headers(cols) if isinstance(cols, list) else [f"Column{i + 1}" for i in range(max((len(r) for r in rows), default=0))],
                    rows=[list(r) for r in rows],
                ),
                "Table.FromRows",
            ),
            "Table.FillDown": MCallable(lambda t, cols: self._tbl_fill(t, cols, down=True), "Table.FillDown"),
            "Table.FillUp": MCallable(lambda t, cols: self._tbl_fill(t, cols, down=False), "Table.FillUp"),
            "Table.ReplaceValue": MCallable(self._tbl_replace_value, "Table.ReplaceValue"),
            "Table.SplitColumn": MCallable(self._tbl_split_column, "Table.SplitColumn"),
            "Table.CombineColumns": MCallable(self._tbl_combine_columns, "Table.CombineColumns"),
            "Table.NestedJoin": MCallable(self._tbl_nested_join, "Table.NestedJoin"),
            "Table.ExpandTableColumn": MCallable(self._tbl_expand_table_column, "Table.ExpandTableColumn"),
            "Table.Join": MCallable(self._tbl_join, "Table.Join"),
            "Table.Combine": MCallable(self._tbl_combine, "Table.Combine"),
            "Table.Group": MCallable(self._tbl_group, "Table.Group"),
            "Table.Pivot": MCallable(self._tbl_pivot, "Table.Pivot"),
            "Table.Unpivot": MCallable(
                lambda t, pcols, acol, vcol: self._tbl_unpivot(t, pcols, acol, vcol, other=False),
                "Table.Unpivot",
            ),
            "Table.UnpivotOtherColumns": MCallable(
                lambda t, pcols, acol, vcol: self._tbl_unpivot(t, pcols, acol, vcol, other=True),
                "Table.UnpivotOtherColumns",
            ),

            # Text.*
            "Text.Trim": MCallable(lambda s, ch=None: None if s is None else str(s).strip(ch), "Text.Trim"),
            "Text.TrimStart": MCallable(lambda s, ch=None: None if s is None else str(s).lstrip(ch), "Text.TrimStart"),
            "Text.TrimEnd": MCallable(lambda s, ch=None: None if s is None else str(s).rstrip(ch), "Text.TrimEnd"),
            "Text.Clean": MCallable(
                lambda s: None if s is None else "".join(c for c in str(s) if ord(c) >= 32),
                "Text.Clean",
            ),
            "Text.Upper": MCallable(lambda s: None if s is None else str(s).upper(), "Text.Upper"),
            "Text.Lower": MCallable(lambda s: None if s is None else str(s).lower(), "Text.Lower"),
            "Text.Proper": MCallable(lambda s: None if s is None else str(s).title(), "Text.Proper"),
            "Text.Length": MCallable(lambda s: None if s is None else len(str(s)), "Text.Length"),
            "Text.Start": MCallable(lambda s, n: None if s is None else str(s)[: int(n)], "Text.Start"),
            "Text.End": MCallable(lambda s, n: None if s is None else ("" if int(n) <= 0 else str(s)[-int(n) :]), "Text.End"),
            "Text.Middle": MCallable(
                lambda s, start, count=None: None if s is None else (str(s)[int(start) :] if count is None else str(s)[int(start) : int(start) + int(count)]),
                "Text.Middle",
            ),
            "Text.Range": MCallable(
                lambda s, offset, count=None: None if s is None else (str(s)[int(offset) :] if count is None else str(s)[int(offset) : int(offset) + int(count)]),
                "Text.Range",
            ),
            "Text.Contains": MCallable(
                lambda s, sub, cmp=0: False if s is None or sub is None else ((str(sub).lower() in str(s).lower()) if _ci_cmp(cmp) else (str(sub) in str(s))),
                "Text.Contains",
            ),
            "Text.StartsWith": MCallable(
                lambda s, sub, cmp=0: False if s is None or sub is None else (str(s).lower().startswith(str(sub).lower()) if _ci_cmp(cmp) else str(s).startswith(str(sub))),
                "Text.StartsWith",
            ),
            "Text.EndsWith": MCallable(
                lambda s, sub, cmp=0: False if s is None or sub is None else (str(s).lower().endswith(str(sub).lower()) if _ci_cmp(cmp) else str(s).endswith(str(sub))),
                "Text.EndsWith",
            ),
            "Text.Replace": MCallable(
                lambda s, old, new: None if s is None else str(s).replace("" if old is None else str(old), "" if new is None else str(new)),
                "Text.Replace",
            ),
            "Text.Split": MCallable(lambda s, sep: [] if s is None else str(s).split(str(sep)), "Text.Split"),
            "Text.Combine": MCallable(
                lambda lst, sep="": str(sep).join("" if x is None else str(x) for x in lst),
                "Text.Combine",
            ),
            "Text.From": MCallable(lambda v: None if v is None else _coerce_m_value(v, "text"), "Text.From"),
            "Text.PadStart": MCallable(
                lambda s, cnt, ch=" ": None if s is None else str(s).rjust(int(cnt), str(ch)[0] if ch else " "),
                "Text.PadStart",
            ),
            "Text.PadEnd": MCallable(
                lambda s, cnt, ch=" ": None if s is None else str(s).ljust(int(cnt), str(ch)[0] if ch else " "),
                "Text.PadEnd",
            ),
            "Text.BeforeDelimiter": MCallable(
                lambda s, d, idx=0: (
                    None
                    if s is None
                    else (
                        str(d).join(str(s).split(str(d))[: int(idx) + 1])
                        if (str(d) and int(idx) >= 0 and len(str(s).split(str(d))) > int(idx) + 1)
                        else str(s)
                    )
                ),
                "Text.BeforeDelimiter",
            ),
            "Text.AfterDelimiter": MCallable(
                lambda s, d, idx=0: None if s is None else (str(s).split(str(d), int(idx) + 1)[-1] if str(d) in str(s) else ""),
                "Text.AfterDelimiter",
            ),
            "Text.PositionOf": MCallable(
                lambda s, sub, occ=0: -1 if s is None or sub is None else (str(s).find(str(sub)) if occ == 0 else [i for i in range(len(str(s))) if str(s).startswith(str(sub), i)]),
                "Text.PositionOf",
            ),

            # Number.* / Int64.*
            "Number.From": MCallable(lambda v: None if v is None else _coerce_m_value(v, "number"), "Number.From"),
            "Number.FromText": MCallable(lambda v: None if v is None else float(str(v).replace(",", "").strip()), "Number.FromText"),
            "Number.ToText": MCallable(
                lambda v, fmt=None: None if v is None else (f"{_to_number(v):.2f}" if isinstance(fmt, str) and "2" in fmt else str(v)),
                "Number.ToText",
            ),
            "Number.Round": MCallable(
                lambda v, digits=0: None if v is None else round(_to_number(v), int(digits)),
                "Number.Round",
            ),
            "Number.RoundUp": MCallable(
                lambda v, digits=0: None if v is None else math.ceil(_to_number(v) * (10 ** int(digits))) / (10 ** int(digits)),
                "Number.RoundUp",
            ),
            "Number.RoundDown": MCallable(
                lambda v, digits=0: None if v is None else math.floor(_to_number(v) * (10 ** int(digits))) / (10 ** int(digits)),
                "Number.RoundDown",
            ),
            "Number.Abs": MCallable(lambda v: None if v is None else abs(_to_number(v)), "Number.Abs"),
            "Number.Mod": MCallable(lambda a, b: None if a is None or b is None else _to_number(a) % _to_number(b), "Number.Mod"),
            "Number.IntegerDivide": MCallable(lambda a, b: None if a is None or b is None else int(_to_number(a) // _to_number(b)), "Number.IntegerDivide"),
            "Number.Power": MCallable(lambda a, b: None if a is None or b is None else _to_number(a) ** _to_number(b), "Number.Power"),
            "Number.Sqrt": MCallable(lambda v: None if v is None else math.sqrt(_to_number(v)), "Number.Sqrt"),
            "Number.Sign": MCallable(lambda v: None if v is None else (1 if _to_number(v) > 0 else (-1 if _to_number(v) < 0 else 0)), "Number.Sign"),
            "Int64.From": MCallable(lambda v: None if v is None else _coerce_m_value(v, "int64"), "Int64.From"),

            # Date.* / DateTime.* / Duration.*
            "Date.From": MCallable(lambda v: None if v is None else _parse_temporal_date(v), "Date.From"),
            "Date.Year": MCallable(lambda v: _date_part(v, lambda d: d.year), "Date.Year"),
            "Date.Month": MCallable(lambda v: _date_part(v, lambda d: d.month), "Date.Month"),
            "Date.Day": MCallable(lambda v: _date_part(v, lambda d: d.day), "Date.Day"),
            "Date.DayOfWeek": MCallable(lambda v: _date_part(v, lambda d: (d.weekday() + 1) % 7), "Date.DayOfWeek"),
            "Date.DayOfYear": MCallable(lambda v: _date_part(v, lambda d: d.timetuple().tm_yday), "Date.DayOfYear"),
            "Date.QuarterOfYear": MCallable(lambda v: _date_part(v, lambda d: ((d.month - 1) // 3) + 1), "Date.QuarterOfYear"),
            "Date.AddDays": MCallable(lambda v, n: _date_part(v, lambda d: (d.date() + dt.timedelta(days=int(n)))), "Date.AddDays"),
            "Date.AddMonths": MCallable(lambda v, n: _date_part(v, lambda d: _add_months(d, int(n))), "Date.AddMonths"),
            "Date.AddYears": MCallable(lambda v, n: _date_part(v, lambda d: _add_months(d, int(n) * 12)), "Date.AddYears"),
            "Date.StartOfMonth": MCallable(lambda v: _date_part(v, lambda d: dt.date(d.year, d.month, 1)), "Date.StartOfMonth"),
            "Date.EndOfMonth": MCallable(
                lambda v: _date_part(v, lambda d: dt.date(d.year, d.month, calendar.monthrange(d.year, d.month)[1])),
                "Date.EndOfMonth",
            ),
            "Date.ToText": MCallable(
                lambda v, fmt=None: _date_part(
                    v,
                    lambda d: d.strftime(fmt.replace("yyyy", "%Y").replace("MM", "%m").replace("dd", "%d")) if isinstance(fmt, str) else d.strftime("%Y-%m-%d"),
                ),
                "Date.ToText",
            ),
            "Date.DaysInMonth": MCallable(lambda v: _date_part(v, lambda d: calendar.monthrange(d.year, d.month)[1]), "Date.DaysInMonth"),
            "DateTime.From": MCallable(lambda v: None if v is None else _parse_temporal_datetime(v), "DateTime.From"),
            "DateTime.Date": MCallable(lambda v: _date_part(v, lambda d: d.date()), "DateTime.Date"),
            "DateTime.LocalNow": MCallable(lambda: dt.datetime.now(), "DateTime.LocalNow"),
            "DateTime.FixedLocalNow": MCallable(lambda: dt.datetime.now(), "DateTime.FixedLocalNow"),
            "Duration.Days": MCallable(lambda dur: int(dur.days) if isinstance(dur, MDuration) else int(dur), "Duration.Days"),
            "Duration.TotalDays": MCallable(lambda dur: dur.total_days if isinstance(dur, MDuration) else float(dur), "Duration.TotalDays"),

            # List.*
            "List.Sum": MCallable(
                lambda lst: (
                    None
                    if not (xs := [x for x in _unwrap_list_or_col(lst) if x is not None and x != ""])
                    else (
                        sum(xs)
                        if all(isinstance(x, int) and not isinstance(x, bool) for x in xs)
                        else sum(_to_number(x) for x in xs)
                    )
                ),
                "List.Sum",
            ),
            "List.Average": MCallable(
                lambda lst: (
                    (lambda xs: sum(xs) / len(xs) if xs else None)(
                        [_to_number(x) for x in _unwrap_list_or_col(lst) if x is not None and x != ""]
                    )
                ),
                "List.Average",
            ),
            "List.Min": MCallable(
                lambda lst: (lambda xs: min(xs) if xs else None)([x for x in _unwrap_list_or_col(lst) if x is not None]),
                "List.Min",
            ),
            "List.Max": MCallable(
                lambda lst: (lambda xs: max(xs) if xs else None)([x for x in _unwrap_list_or_col(lst) if x is not None]),
                "List.Max",
            ),
            "List.Count": MCallable(lambda lst: len(_unwrap_list_or_col(lst)), "List.Count"),
            "List.NonNullCount": MCallable(lambda lst: sum(1 for x in _unwrap_list_or_col(lst) if x is not None), "List.NonNullCount"),
            "List.Distinct": MCallable(
                lambda lst: list({ _m_norm_key(x): x for x in _unwrap_list_or_col(lst) }.values()),
                "List.Distinct",
            ),
            "List.Contains": MCallable(lambda lst, val: any(_m_eq(x, val) for x in _unwrap_list_or_col(lst)), "List.Contains"),
            "List.Transform": MCallable(
                lambda lst, fn: [self._call_m(fn, [x], depth=1) for x in _unwrap_list_or_col(lst)],
                "List.Transform",
            ),
            "List.Select": MCallable(
                lambda lst, fn: [x for x in _unwrap_list_or_col(lst) if self._call_m(fn, [x], depth=1) is True],
                "List.Select",
            ),
            "List.Combine": MCallable(lambda lists: [x for sub in lists for x in _unwrap_list_or_col(sub)], "List.Combine"),
            "List.Sort": MCallable(
                lambda lst, order=0: sorted(_unwrap_list_or_col(lst), key=lambda x: _sort_key(x, ascending=(order != 1))),
                "List.Sort",
            ),
            "List.Reverse": MCallable(lambda lst: list(reversed(_unwrap_list_or_col(lst))), "List.Reverse"),
            "List.First": MCallable(lambda lst, d=None: (lambda xs: xs[0] if xs else d)(_unwrap_list_or_col(lst)), "List.First"),
            "List.Last": MCallable(lambda lst, d=None: (lambda xs: xs[-1] if xs else d)(_unwrap_list_or_col(lst)), "List.Last"),
            "List.FirstN": MCallable(lambda lst, n: _unwrap_list_or_col(lst)[: int(n)], "List.FirstN"),
            "List.Skip": MCallable(lambda lst, n=1: _unwrap_list_or_col(lst)[int(n) :], "List.Skip"),

            # Record.* / Logical.* / Value.*
            "Record.Field": MCallable(lambda rec, f: _record_field(rec, str(f)), "Record.Field"),
            "Record.FieldOrDefault": MCallable(lambda rec, f, d=None: _record_field(rec, str(f), optional=True) if str(f).lower() in {k.lower() for k in rec} else d, "Record.FieldOrDefault"),
            "Record.FieldNames": MCallable(lambda rec: list(rec.keys()), "Record.FieldNames"),
            "Record.FieldValues": MCallable(lambda rec: list(rec.values()), "Record.FieldValues"),
            "Record.HasFields": MCallable(
                lambda rec, flds: all(f.lower() in {k.lower() for k in rec} for f in _norm_cols_arg(flds)),
                "Record.HasFields",
            ),
            "Record.SelectFields": MCallable(
                lambda rec, flds: {f: _record_field(rec, f) for f in _norm_cols_arg(flds)},
                "Record.SelectFields",
            ),
            "Record.RemoveFields": MCallable(
                lambda rec, flds: {k: v for k, v in rec.items() if k.lower() not in {x.lower() for x in _norm_cols_arg(flds)}},
                "Record.RemoveFields",
            ),
            "Record.Combine": MCallable(lambda recs: {k: v for r in recs for k, v in r.items()}, "Record.Combine"),
            "Logical.From": MCallable(lambda v: None if v is None else _coerce_m_value(v, "logical"), "Logical.From"),
            "Logical.ToText": MCallable(lambda v: "true" if v else "false", "Logical.ToText"),
            "Value.Equals": MCallable(_m_eq, "Value.Equals"),
            "Value.Is": MCallable(_m_is_type, "Value.Is"),
        }
        return reg


class _DynamicCurrentWorkbook:
    """Smart wrapper for ``Excel.CurrentWorkbook()`` supporting both tables and sheet!range keys."""

    def __init__(self, bridge: Any | None, resolve_query: Callable[[str], TabularData] | None, default_sheet: str | None) -> None:
        self.bridge = bridge
        self.resolve_query = resolve_query
        self.default_sheet = default_sheet

    def lookup(self, name: str) -> TabularData:
        from hms_excel.data_tools import power_query as pq

        if self.bridge is not None:
            if hasattr(self.bridge, "get_range"):
                try:
                    return self.bridge.get_range(self.default_sheet, name)
                except ValueError:
                    pass
            else:
                try:
                    return pq.from_sheet_range(self.bridge, self.default_sheet, name)
                except (ValueError, KeyError):
                    pass
        if self.resolve_query is not None:
            return self.resolve_query(name)
        raise MRuntimeError(f"Workbook table or query not found in Excel.CurrentWorkbook(): {name!r}")

    def to_tabular(self) -> TabularData:
        from hms_excel.data_tools import power_query as pq

        rows: list[list[Any]] = []
        if self.bridge is not None and hasattr(self.bridge, "list_tables"):
            for tbl in self.bridge.list_tables(sheet=None):
                tname = str(tbl.get("name", ""))
                try:
                    tval = pq.from_sheet_range(self.bridge, None, tname)
                except Exception:  # noqa: BLE001
                    tval = TabularData(columns=[], rows=[])
                rows.append([tval, tname])
        return TabularData(columns=["Content", "Name"], rows=rows)


def evaluate_m_script(
    script: str,
    *,
    bridge: Any | None = None,
    resolve_query: Callable[[str], TabularData] | None = None,
    cancel_event: threading.Event | None = None,
    source_params: dict[str, Any] | None = None,
) -> TabularData:
    """Evaluate a complete Power Query M script and coerce scalar/list results to ``TabularData``."""
    ev = _MEvaluator(
        bridge=bridge,
        resolve_query=resolve_query,
        cancel_event=cancel_event,
        source_params=source_params,
    )
    res = ev.eval_script(script)
    if isinstance(res, TabularData):
        return res
    if isinstance(res, dict):
        return TabularData(columns=list(res.keys()), rows=[list(res.values())])
    if isinstance(res, list):
        if res and all(isinstance(x, dict) for x in res):
            return ev._tbl_from_records(res)
        return TabularData(columns=["Value"], rows=[[x] for x in res])
    return TabularData(columns=["Value"], rows=[[res]])


def eval_m_row_expr(expr: str, row_map: dict[str, Any]) -> Any:
    """Evaluate a single-row Power Query M expression with `[Col]` fields bound from ``row_map``."""
    ev = _MEvaluator()
    return ev.eval_expression_with_row(expr, row_map)


def eval_m_callable(fn_expr: str, arg: Any, *, cancel_event: threading.Event | None = None) -> Any:
    """Evaluate an M function expression (e.g. ``Text.Upper`` or ``each _ * 2``) on ``arg``."""
    ev = _MEvaluator(cancel_event=cancel_event)
    fn_val = ev.eval_node(parse_m_ast(fn_expr), {}, depth=0)
    return ev._call_m(fn_val, [arg], depth=1)


def eval_m_step_expr(
    expr: str,
    prev_bindings: dict[str, Any],
    *,
    bridge: Any | None = None,
    resolve_query: Callable[[str], TabularData] | None = None,
    cancel_event: threading.Event | None = None,
) -> Any:
    """Evaluate a single M step expression with prior step bindings in scope."""
    ev = _MEvaluator(bridge=bridge, resolve_query=resolve_query, cancel_event=cancel_event)
    return ev.eval_node(parse_m_ast(expr), dict(prev_bindings), depth=0)
