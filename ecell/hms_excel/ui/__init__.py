"""PySide6 Excel UI widgets for HMS-ECELL."""

from __future__ import annotations

import importlib
from typing import Any

_LAZY_EXPORTS: dict[str, tuple[str, str]] = {
    "BackstageView": ("hms_excel.ui.backstage", "BackstageView"),
    "CellEditor": ("hms_excel.ui.cell_editor", "CellEditor"),
    "ExcelRibbon": ("hms_excel.ui.ribbon", "ExcelRibbon"),
    "ExcelStatusBar": ("hms_excel.ui.status_bar", "ExcelStatusBar"),
    "FindReplaceDialog": ("hms_excel.ui.dialogs", "FindReplaceDialog"),
    "FormatCellsDialog": ("hms_excel.ui.dialogs", "FormatCellsDialog"),
    "FormulaBar": ("hms_excel.ui.formula_bar", "FormulaBar"),
    "GoToSpecialDialog": ("hms_excel.ui.dialogs", "GoToSpecialDialog"),
    "GridCanvas": ("hms_excel.ui.grid_canvas", "GridCanvas"),
    "SheetTabBar": ("hms_excel.ui.sheet_tabs", "SheetTabBar"),
}

__all__ = list(_LAZY_EXPORTS.keys())


def __getattr__(name: str) -> Any:
    target = _LAZY_EXPORTS.get(name)
    if target is None:
        raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
    mod_name, attr_name = target
    value = getattr(importlib.import_module(mod_name), attr_name)
    globals()[name] = value
    return value


def __dir__() -> list[str]:
    return sorted(set(globals()) | set(__all__))

