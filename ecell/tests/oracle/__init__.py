from __future__ import annotations

from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from .run_differential import (
        CheckResult,
        DifferentialReport,
        find_excelcnv_exe,
        is_excel_com_available,
        run_differential_suite,
    )

__all__ = [
    "CheckResult",
    "DifferentialReport",
    "find_excelcnv_exe",
    "is_excel_com_available",
    "run_differential_suite",
]


def __getattr__(name: str):
    if name in __all__:
        from . import run_differential

        return getattr(run_differential, name)
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
