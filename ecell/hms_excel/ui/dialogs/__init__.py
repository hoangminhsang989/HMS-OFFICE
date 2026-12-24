"""PySide6 dialogs for HMS-ECELL with lazy submodule loading."""

from __future__ import annotations

import importlib
from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:
    from hms_excel.ui.dialogs.auto_filter_popup import AutoFilterPopup
    from hms_excel.ui.dialogs.automation_console import (
        AutomationConsoleDialog,
        RecalcDiagnosticsDialog,
    )
    from hms_excel.ui.dialogs.chart_dialog import ChartDialog
    from hms_excel.ui.dialogs.conditional_formatting import ConditionalFormattingDialog
    from hms_excel.ui.dialogs.create_table import CreateTableDialog
    from hms_excel.ui.dialogs.csv_import import CsvImportDialog
    from hms_excel.ui.dialogs.data_model_dialog import DataModelDialog
    from hms_excel.ui.dialogs.data_tools_dialogs import (
        ConsolidateDialog,
        DataTableDialog,
        EditLinksDialog,
        ForecastSheetDialog,
        GoalSeekDialog,
        RemoveDuplicatesDialog,
        ScenarioManagerDialog,
        SubtotalDialog,
    )
    from hms_excel.ui.dialogs.data_validation import DataValidationDialog
    from hms_excel.ui.dialogs.drawing_tools import (
        CommentDialog,
        DrawingToolsDialog,
        ShapeEditDialog,
    )
    from hms_excel.ui.dialogs.evaluate_formula import EvaluateFormulaDialog
    from hms_excel.ui.dialogs.find_replace import FindReplaceDialog
    from hms_excel.ui.dialogs.format_cells import FormatCellsDialog
    from hms_excel.ui.dialogs.goto_special import GoToSpecialDialog
    from hms_excel.ui.dialogs.help_dialog import HelpDialog
    from hms_excel.ui.dialogs.hyperlink_dialog import HyperlinkDialog
    from hms_excel.ui.dialogs.insert_function import InsertFunctionDialog
    from hms_excel.ui.dialogs.name_manager import NameManagerDialog
    from hms_excel.ui.dialogs.officejs_pane import OfficeJsTaskPane
    from hms_excel.ui.dialogs.page_setup_dialog import PageSetupDialog
    from hms_excel.ui.dialogs.paste_special import PasteSpecialDialog
    from hms_excel.ui.dialogs.pivot_builder import PivotBuilderPane
    from hms_excel.ui.dialogs.power_query_dialog import (
        PowerQueryDialog,
        QueriesConnectionsDialog,
    )
    from hms_excel.ui.dialogs.print_preview_dialog import (
        PrintPreviewDialog,
        PrintPreviewWidget,
    )
    from hms_excel.ui.dialogs.protect_dialog import (
        AllowEditRangesDialog,
        EncryptWorkbookDialog,
        PasswordPromptDialog,
        ProtectSheetDialog,
        ProtectWorkbookDialog,
    )
    from hms_excel.ui.dialogs.solver_dialog import SolverDialog
    from hms_excel.ui.dialogs.sort_dialog import SortDialog
    from hms_excel.ui.dialogs.sparkline_dialog import SparklineDialog
    from hms_excel.ui.dialogs.text_to_columns import TextToColumnsDialog
    from hms_excel.ui.dialogs.toolpak_dialog import DataAnalysisDialog
    from hms_excel.ui.dialogs.vba_inspector import (
        VbaCodeEditor,
        VbaInspectorDialog,
        VbaSyntaxHighlighter,
    )
    from hms_excel.ui.dialogs.vba_userform_designer import VbaUserFormDesignerWidget
    from hms_excel.ui.dialogs.vba_userform_runner import VbaUserFormDialog
    from hms_excel.ui.dialogs.xll_manager import XllManagerDialog
    from hms_excel.ui.dialogs.collab_pane import (
        CoAuthorTrackChangesDialog,
        HostApprovalDialog,
        SharedLanOpenDialog,
    )
    from hms_excel.ui.dialogs.comments_pane import ThreadedCommentsDialog
    from hms_excel.ui.dialogs.review_dialogs import (
        AccessibilityCheckerDialog,
        DigitalSignaturesDialog,
        DocumentInspectorDialog,
    )
    from hms_excel.ui.dialogs.view_dialogs import (
        ArrangeWindowsDialog,
        CustomViewsDialog,
        WatchWindowDialog,
    )

_LAZY_EXPORTS: dict[str, str] = {
    "AccessibilityCheckerDialog": "hms_excel.ui.dialogs.review_dialogs",
    "AllowEditRangesDialog": "hms_excel.ui.dialogs.protect_dialog",
    "ArrangeWindowsDialog": "hms_excel.ui.dialogs.view_dialogs",
    "AutoFilterPopup": "hms_excel.ui.dialogs.auto_filter_popup",
    "AutomationConsoleDialog": "hms_excel.ui.dialogs.automation_console",
    "ChartDialog": "hms_excel.ui.dialogs.chart_dialog",
    "CoAuthorTrackChangesDialog": "hms_excel.ui.dialogs.collab_pane",
    "CommentDialog": "hms_excel.ui.dialogs.drawing_tools",
    "ConditionalFormattingDialog": "hms_excel.ui.dialogs.conditional_formatting",
    "ConsolidateDialog": "hms_excel.ui.dialogs.data_tools_dialogs",
    "CreateTableDialog": "hms_excel.ui.dialogs.create_table",
    "CsvImportDialog": "hms_excel.ui.dialogs.csv_import",
    "CustomViewsDialog": "hms_excel.ui.dialogs.view_dialogs",
    "DataAnalysisDialog": "hms_excel.ui.dialogs.toolpak_dialog",
    "DataModelDialog": "hms_excel.ui.dialogs.data_model_dialog",
    "DataTableDialog": "hms_excel.ui.dialogs.data_tools_dialogs",
    "DataValidationDialog": "hms_excel.ui.dialogs.data_validation",
    "DigitalSignaturesDialog": "hms_excel.ui.dialogs.review_dialogs",
    "DocumentInspectorDialog": "hms_excel.ui.dialogs.review_dialogs",
    "DrawingToolsDialog": "hms_excel.ui.dialogs.drawing_tools",
    "EditLinksDialog": "hms_excel.ui.dialogs.data_tools_dialogs",
    "EncryptWorkbookDialog": "hms_excel.ui.dialogs.protect_dialog",
    "EvaluateFormulaDialog": "hms_excel.ui.dialogs.evaluate_formula",
    "FindReplaceDialog": "hms_excel.ui.dialogs.find_replace",
    "ForecastSheetDialog": "hms_excel.ui.dialogs.data_tools_dialogs",
    "FormatCellsDialog": "hms_excel.ui.dialogs.format_cells",
    "GoToSpecialDialog": "hms_excel.ui.dialogs.goto_special",
    "GoalSeekDialog": "hms_excel.ui.dialogs.data_tools_dialogs",
    "HelpDialog": "hms_excel.ui.dialogs.help_dialog",
    "HostApprovalDialog": "hms_excel.ui.dialogs.collab_pane",
    "HyperlinkDialog": "hms_excel.ui.dialogs.hyperlink_dialog",
    "InsertFunctionDialog": "hms_excel.ui.dialogs.insert_function",
    "NameManagerDialog": "hms_excel.ui.dialogs.name_manager",
    "OfficeJsTaskPane": "hms_excel.ui.dialogs.officejs_pane",
    "PageSetupDialog": "hms_excel.ui.dialogs.page_setup_dialog",
    "PasswordPromptDialog": "hms_excel.ui.dialogs.protect_dialog",
    "PasteSpecialDialog": "hms_excel.ui.dialogs.paste_special",
    "PivotBuilderPane": "hms_excel.ui.dialogs.pivot_builder",
    "PowerQueryDialog": "hms_excel.ui.dialogs.power_query_dialog",
    "PrintPreviewDialog": "hms_excel.ui.dialogs.print_preview_dialog",
    "PrintPreviewWidget": "hms_excel.ui.dialogs.print_preview_dialog",
    "ProtectSheetDialog": "hms_excel.ui.dialogs.protect_dialog",
    "ProtectWorkbookDialog": "hms_excel.ui.dialogs.protect_dialog",
    "QueriesConnectionsDialog": "hms_excel.ui.dialogs.power_query_dialog",
    "RecalcDiagnosticsDialog": "hms_excel.ui.dialogs.automation_console",
    "RemoveDuplicatesDialog": "hms_excel.ui.dialogs.data_tools_dialogs",
    "ScenarioManagerDialog": "hms_excel.ui.dialogs.data_tools_dialogs",
    "ShapeEditDialog": "hms_excel.ui.dialogs.drawing_tools",
    "SharedLanOpenDialog": "hms_excel.ui.dialogs.collab_pane",
    "SolverDialog": "hms_excel.ui.dialogs.solver_dialog",
    "SortDialog": "hms_excel.ui.dialogs.sort_dialog",
    "SparklineDialog": "hms_excel.ui.dialogs.sparkline_dialog",
    "SubtotalDialog": "hms_excel.ui.dialogs.data_tools_dialogs",
    "TextToColumnsDialog": "hms_excel.ui.dialogs.text_to_columns",
    "ThreadedCommentsDialog": "hms_excel.ui.dialogs.comments_pane",
    "VbaCodeEditor": "hms_excel.ui.dialogs.vba_inspector",
    "VbaInspectorDialog": "hms_excel.ui.dialogs.vba_inspector",
    "VbaSyntaxHighlighter": "hms_excel.ui.dialogs.vba_inspector",
    "VbaUserFormDesignerWidget": "hms_excel.ui.dialogs.vba_userform_designer",
    "VbaUserFormDialog": "hms_excel.ui.dialogs.vba_userform_runner",
    "WatchWindowDialog": "hms_excel.ui.dialogs.view_dialogs",
    "XllManagerDialog": "hms_excel.ui.dialogs.xll_manager",
}

__all__ = sorted(_LAZY_EXPORTS)


def __getattr__(name: str) -> Any:
    mod_path = _LAZY_EXPORTS.get(name)
    if mod_path is None:
        raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
    mod = importlib.import_module(mod_path)
    value = getattr(mod, name)
    globals()[name] = value
    return value


def __dir__() -> list[str]:
    return sorted({*globals(), *__all__})
