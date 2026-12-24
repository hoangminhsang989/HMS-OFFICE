"""Controlled Python macro runner for executing HMS-ECELL automation scripts."""

from __future__ import annotations

import builtins as _py_builtins
import contextlib
import io
from typing import Any

from . import enums as _enums
from .enums import XlConstants, constants
from .range_obj import Range

DEFAULT_ALLOWED_MODULES: frozenset[str] = frozenset(
    {
        "collections",
        "datetime",
        "decimal",
        "fractions",
        "functools",
        "hms_excel.automation",
        "hms_excel.automation.enums",
        "itertools",
        "json",
        "math",
        "re",
        "statistics",
        "string",
        "time",
        "typing",
    }
)

_SAFE_BUILTIN_NAMES: tuple[str, ...] = (
    "abs",
    "all",
    "any",
    "ascii",
    "bin",
    "bool",
    "bytearray",
    "bytes",
    "callable",
    "chr",
    "complex",
    "dict",
    "divmod",
    "enumerate",
    "Exception",
    "filter",
    "float",
    "format",
    "frozenset",
    "getattr",
    "hasattr",
    "hash",
    "hex",
    "ImportError",
    "IndexError",
    "int",
    "isinstance",
    "issubclass",
    "iter",
    "KeyError",
    "len",
    "list",
    "map",
    "max",
    "min",
    "next",
    "object",
    "oct",
    "ord",
    "pow",
    "print",
    "range",
    "repr",
    "reversed",
    "round",
    "RuntimeError",
    "set",
    "slice",
    "sorted",
    "str",
    "sum",
    "tuple",
    "TypeError",
    "ValueError",
    "zip",
)


def _make_restricted_import(allowed_modules: frozenset[str]):
    real_import = _py_builtins.__import__

    def _safe_import(
        name: str,
        globals_: Any = None,
        locals_: Any = None,
        fromlist: Any = (),
        level: int = 0,
    ) -> Any:
        if level != 0:
            raise ImportError(f"Relative import blocked in automation sandbox: {name!r}")
        root = name.split(".", 1)[0]
        if name not in allowed_modules and root not in allowed_modules:
            raise ImportError(f"Module import blocked in automation sandbox: {name!r}")
        return real_import(name, globals_, locals_, fromlist, level)

    return _safe_import


def _build_safe_builtins(allowed_modules: frozenset[str]) -> dict[str, Any]:
    safe: dict[str, Any] = {
        name: getattr(_py_builtins, name) for name in _SAFE_BUILTIN_NAMES if hasattr(_py_builtins, name)
    }
    safe["__import__"] = _make_restricted_import(allowed_modules)
    return safe


def run_automation_script(
    app: Any,
    code: str,
    extra_globals: dict[str, Any] | None = None,
    *,
    allowed_modules: frozenset[str] | set[str] | None = None,
    allow_all_imports: bool = False,
) -> dict[str, Any]:
    """Execute a Python automation macro against ``app`` and return execution telemetry.

    Returns ``{"stdout": str, "locals": dict[str, Any], "globals": dict[str, Any]}``.
    Dangerous OS/subprocess imports are blocked by default unless ``allow_all_imports=True``.
    """
    wb = app.ActiveWorkbook
    ws = wb.ActiveSheet

    allowed = (
        DEFAULT_ALLOWED_MODULES
        if allowed_modules is None
        else frozenset(allowed_modules)
    )
    builtins_ns = (
        dict(vars(_py_builtins)) if allow_all_imports else _build_safe_builtins(allowed)
    )

    env: dict[str, Any] = {
        "__builtins__": builtins_ns,
        "app": app,
        "wb": wb,
        "ws": ws,
        "Range": ws.Range,
        "RangeClass": Range,
        "constants": constants,
        "XlConstants": XlConstants,
    }
    for enum_name in _enums.ENUM_NAMES:
        env[enum_name] = getattr(_enums, enum_name)
    if extra_globals:
        env.update(extra_globals)

    stdout_buf = io.StringIO()
    compiled = compile(code, "<hms_excel_macro>", "exec")
    with contextlib.redirect_stdout(stdout_buf):
        exec(compiled, env, env)

    return {
        "stdout": stdout_buf.getvalue(),
        "globals": env,
        "locals": env,
    }
