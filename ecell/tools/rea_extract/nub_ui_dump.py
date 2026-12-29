"""Pure-Python NUB (\\x02\\x10NUB) UIFILE parser and Ribbon command spec builder."""

from __future__ import annotations

import json
import re
import struct
from pathlib import Path
from typing import Any

from tools.rea_extract.pe_reader import PeFile, PeResourceEntry

_NUB_MAGIC = b"\x02\x10NUB\x00"
_LDXF_ASCII_RE = re.compile(rb"[A-Za-z_!][A-Za-z0-9_.:!-]{2,}")
_UTF16_STR_RE = re.compile(rb"(?:[\x20-\x7e\xa0-\xff]\x00){3,}")


def _parse_nub_strtab(data: bytes, pos: int) -> tuple[list[str], int]:
    if pos + 5 > len(data) or data[pos] != 0x02:
        return [], pos
    chunk_len = struct.unpack_from("<I", data, pos + 1)[0]
    chunk_end = pos + chunk_len
    if chunk_end > len(data):
        return [], pos
    p = pos + 5
    if p >= chunk_end:
        return [], chunk_end
    count_width = data[p]
    p += 1
    if count_width == 1:
        count = data[p]
    elif count_width == 2:
        count = struct.unpack_from("<H", data, p)[0]
    elif count_width == 4:
        count = struct.unpack_from("<I", data, p)[0]
    else:
        return [], chunk_end
    p += count_width

    tokens: list[str] = []
    for _ in range(count):
        if p + 3 > chunk_end or data[p] != 0x01:
            break
        p += 1
        slen = struct.unpack_from("<H", data, p)[0]
        p += 2
        if p + slen > chunk_end:
            break
        tokens.append(data[p : p + slen].decode("utf-8", errors="replace"))
        p += slen
    return tokens, chunk_end


def _parse_nub_uifile(entry: PeResourceEntry) -> dict[str, Any]:
    data = entry.data
    has_magic = data[:6] == _NUB_MAGIC
    header_size = struct.unpack_from("<I", data, 6)[0] if len(data) >= 10 else 0
    flags = data[10:13].hex() if len(data) >= 13 else ""
    total_size = struct.unpack_from("<I", data, 13)[0] if len(data) >= 17 else len(data)

    strtab_tokens: list[str] = []
    pos = 17
    has_strtab = False
    if has_magic and len(data) > pos and data[pos] == 0x02:
        strtab_tokens, pos = _parse_nub_strtab(data, pos)
        has_strtab = len(strtab_tokens) > 0

    has_flexdl_ldxf = b"LDXF" in data[:64]
    inline_tokens: list[str] = []
    if not has_strtab and len(data) > 17:
        seen_inline: set[str] = set()
        for match in _LDXF_ASCII_RE.findall(data[17:]):
            tok = match.decode("ascii", errors="ignore")
            if tok != "LDXF" and tok not in seen_inline:
                seen_inline.add(tok)
                inline_tokens.append(tok)

    tokens = strtab_tokens if strtab_tokens else inline_tokens
    return {
        "name_id": entry.name_id,
        "lang_id": entry.lang_id,
        "file_offset": entry.file_offset,
        "size": entry.size,
        "magic_ok": has_magic,
        "header_size": header_size,
        "flags": flags,
        "total_size": total_size,
        "has_strtab": has_strtab,
        "has_flexdl_ldxf": has_flexdl_ldxf,
        "token_count": len(tokens),
        "tokens": tokens,
    }


def _pick_token(
    tokens_set: set[str],
    candidates: list[str],
    fallback: str,
    ordered_tokens: list[str],
) -> str:
    for candidate in candidates:
        if candidate in tokens_set:
            return candidate
    if fallback in tokens_set:
        return fallback
    return ordered_tokens[0] if ordered_tokens else fallback


def _build_ribbon_spec(excel_tokens: list[str], common_tokens: list[str]) -> dict[str, Any]:
    merged_tokens = sorted(set(excel_tokens) | set(common_tokens))
    tok_set = set(merged_tokens)

    def cmd(
        cid: str,
        label: str,
        action: str,
        icon_key: str,
        shortcut: str = "",
        tooltip: str = "",
        nub_candidates: list[str] | None = None,
        fallback_nub: str = "StandardItems",
    ) -> dict[str, Any]:
        return {
            "id": cid,
            "label": label,
            "action": action,
            "icon": None,
            "icon_key": icon_key,
            "shortcut": shortcut,
            "tooltip": tooltip or label,
            "nub_token": _pick_token(tok_set, nub_candidates or [], fallback_nub, merged_tokens),
        }

    qat = [
        cmd("qat.save", "Save", "file.save", "save", "Ctrl+S", "Save workbook", ["BackstageSaveAsButton", "BookCalcSaveExtLinks"]),
        cmd("qat.undo", "Undo", "edit.undo", "undo", "Ctrl+Z", "Undo last edit", ["ThousandRowsUndoDisable", "StandardItems"]),
        cmd("qat.redo", "Redo", "edit.redo", "redo", "Ctrl+Y", "Redo last edit", ["StandardItems"]),
    ]

    tabs = [
        {
            "id": "TabHome",
            "label": "Home",
            "groups": [
                {
                    "id": "GroupClipboard",
                    "label": "Clipboard",
                    "commands": [
                        cmd("home.paste", "Paste", "clipboard.paste", "paste", "Ctrl+V", "Paste clipboard contents", ["Microsoft.Office.Excel.AugLoop.CopilotSmartPaste"]),
                        cmd("home.cut", "Cut", "clipboard.cut", "cut", "Ctrl+X", "Cut selection", ["ExecuteAction"]),
                        cmd("home.copy", "Copy", "clipboard.copy", "copy", "Ctrl+C", "Copy selection", ["CopyToClipboardButton"]),
                        cmd("home.format_painter", "Format Painter", "format.painter", "format_painter", "", "Copy formatting from selection (double-click to lock)", ["FormatObjectWrapperListener", "BackgroundFill"]),
                    ],
                },
                {
                    "id": "GroupFont",
                    "label": "Font",
                    "commands": [
                        cmd("home.bold", "Bold", "format.bold", "bold", "Ctrl+B", "Toggle bold text", ["Bold", "StandardItems"]),
                        cmd("home.italic", "Italic", "format.italic", "italic", "Ctrl+I", "Toggle italic text", ["Italic", "StandardItems"]),
                        cmd("home.underline", "Underline", "format.underline", "underline", "Ctrl+U", "Toggle underline", ["Underline", "FontName"]),
                        cmd("home.strikethrough", "Strike", "format.strikethrough", "strikethrough", "Ctrl+5", "Toggle strikethrough", ["FontName", "StandardItems"]),
                        cmd("home.borders", "Borders", "format.borders", "borders", "", "Apply cell borders", ["BorderType", "BorderColor"]),
                        cmd("home.fill_color", "Fill", "format.fill_color", "fill_color", "", "Apply cell background color", ["BackgroundFill", "FillColorTypeSelection"]),
                        cmd("home.font_color", "Color", "format.font_color", "font_color", "", "Apply text font color", ["FontName", "BorderColor"]),
                    ],
                },
                {
                    "id": "GroupAlignment",
                    "label": "Alignment",
                    "commands": [
                        cmd("home.align_top", "Top", "format.align_top", "align_top", "", "Align text to top", ["TextAlign", "LTRLayout"]),
                        cmd("home.align_middle", "Middle", "format.align_middle", "align_middle", "", "Center text vertically", ["TextAlign", "LTRLayout"]),
                        cmd("home.align_bottom", "Bottom", "format.align_bottom", "align_bottom", "", "Align text to bottom", ["TextAlign", "LTRLayout"]),
                        cmd("home.align_left", "Align Left", "format.align_left", "align_left", "", "Align text left", ["TextAlign", "LTRLayout"]),
                        cmd("home.align_center", "Center", "format.align_center", "align_center", "", "Center text", ["Microsoft.Office.Excel.CenterAcrossSelectionInRibbonEnabled"]),
                        cmd("home.align_right", "Align Right", "format.align_right", "align_right", "", "Align text right", ["AlignRight", "LTRLayout"]),
                        cmd("home.wrap_text", "Wrap Text", "format.wrap_text", "wrap_text", "", "Wrap long text into multiple lines", ["Wrap", "TextAlign"]),
                        cmd("home.merge_center", "Merge & Center", "format.merge_center", "merge_center", "", "Combine and center selected cells", ["!MergeConditionalFormattingEnabled", "Merge Status"]),
                        cmd("home.indent_inc", "Indent +", "format.indent_inc", "indent_inc", "", "Increase indent", ["Indent", "IndentationLevel"]),
                        cmd("home.indent_dec", "Indent -", "format.indent_dec", "indent_dec", "", "Decrease indent", ["Indent", "IndentationLevel"]),
                    ],
                },
                {
                    "id": "GroupNumber",
                    "label": "Number",
                    "commands": [
                        cmd("home.format_currency", "Currency", "format.number_currency", "currency", "", "Format as currency", ["Currency", "CurrencyFormatDS"]),
                        cmd("home.format_percent", "Percent", "format.number_percent", "percent", "Ctrl+Shift+%", "Format as percentage", ["AutoPercent", "EnterPercentage"]),
                        cmd("home.format_comma", "Comma", "format.number_comma", "comma", "", "Format with thousands separator", ["ComboNumberFormats", "StandardItems"]),
                        cmd("home.decimal_inc", ".00+", "format.decimal_inc", "decimal_inc", "", "Increase decimal places", ["DecimalPlaces", "HasDecimalPlaces"]),
                        cmd("home.decimal_dec", ".00-", "format.decimal_dec", "decimal_dec", "", "Decrease decimal places", ["DecimalPlaces", "HasDecimalPlaces"]),
                        cmd("home.format_cells", "Format Cells", "format.dialog", "format_cells", "Ctrl+1", "Open Format Cells dialog", ["ComboNumberFormats", "RowColSizeDialogStyle"]),
                    ],
                },
                {
                    "id": "GroupStyles",
                    "label": "Styles",
                    "commands": [
                        cmd("home.cond_format", "Conditional Formatting", "style.conditional_formatting", "conditional_formatting", "", "Highlight cells with rules", ["Microsoft.Office.Excel.ConditionalFormattingSuggestion"]),
                        cmd("home.cell_styles", "Cell Styles", "style.cell_styles", "cell_styles", "", "Apply built-in cell style presets", ["#styleListView", "StandardItems"]),
                    ],
                },
                {
                    "id": "GroupCells",
                    "label": "Cells",
                    "commands": [
                        cmd("home.insert_cell", "Insert", "cells.insert", "insert_cells", "", "Insert cells or rows", ["Microsoft.Excel.DataGrid"]),
                        cmd("home.delete_cell", "Delete", "cells.delete", "delete_cells", "", "Delete cells or rows", ["Microsoft.Excel.DataGrid"]),
                        cmd("home.autofit_col", "AutoFit Col", "cells.autofit_col", "autofit_col", "", "AutoFit column width", ["RowColSizeDialogStyle", "Microsoft.Excel.DataGrid"]),
                        cmd("home.autofit_row", "AutoFit Row", "cells.autofit_row", "autofit_row", "", "AutoFit row height", ["RowColSizeDialogStyle", "Microsoft.Excel.DataGrid"]),
                    ],
                },
                {
                    "id": "GroupEditing",
                    "label": "Editing",
                    "commands": [
                        cmd("home.autosum", "AutoSum", "formula.autosum", "autosum", "Alt+=", "Insert SUM formula", ["BasicFormulasList", "MajorItems"]),
                        cmd("home.clear", "Clear", "edit.clear", "clear", "Delete", "Clear selected cells", ["StandardItems"]),
                        cmd("home.find", "Find", "edit.find", "find", "Ctrl+F", "Find text in worksheet or workbook", ["GoToDialog", "ReplaceCaption"]),
                        cmd("home.replace", "Replace", "edit.replace", "replace", "Ctrl+H", "Find and replace text", ["ReplaceCaption", "GoToDialog"]),
                        cmd("home.goto_special", "Go To Special", "edit.goto_special", "goto_special", "Ctrl+G", "Select cells by type", ["GoToDialog", "GotoDialogStyle"]),
                    ],
                },
            ],
        },
        {
            "id": "TabInsert",
            "label": "Insert",
            "groups": [
                {
                    "id": "GroupTables",
                    "label": "Tables",
                    "commands": [
                        cmd("insert.pivot", "PivotTable", "insert.pivottable", "pivot_table", "", "Create PivotTable", ["Microsoft.Office.Excel.RefactorPivotTableShowDetails"]),
                        cmd("insert.table", "Table", "insert.table", "table", "Ctrl+T", "Create formatted table", ["#ImplicitTableDialogStyle", "CreateTable", "Microsoft.Excel.DataGrid"]),
                    ],
                },
                {
                    "id": "GroupIllustrations",
                    "label": "Illustrations",
                    "commands": [
                        cmd("insert.pictures", "Pictures", "insert.pictures", "pictures", "", "Insert picture from file", ["CopyPictureDialog", "StandardItems"]),
                        cmd("insert.shapes", "Shapes", "insert.shapes", "shapes", "", "Insert shape on worksheet", ["DrawAndHoldInkToShape", "StandardItems"]),
                        cmd("insert.textbox", "Text Box", "insert.textbox", "textbox", "", "Insert floating text box", ["ContainedTextbox", "StandardItems"]),
                    ],
                },
                {
                    "id": "GroupCharts",
                    "label": "Charts",
                    "commands": [
                        cmd("insert.chart_column", "Column", "insert.chart_column", "chart_column", "", "Insert column chart", ["Microsoft.Office.Excel.ChartDesigner"]),
                        cmd("insert.chart_line", "Line", "insert.chart_line", "chart_line", "", "Insert line chart", ["Microsoft.Office.Excel.AAChartingRibbon"]),
                        cmd("insert.chart_pie", "Pie", "insert.chart_pie", "chart_pie", "", "Insert pie chart", ["ChartType", "StandardItems"]),
                        cmd("insert.chart_bar", "Bar", "insert.chart_bar", "chart_bar", "", "Insert bar chart", ["ChartType", "StandardItems"]),
                        cmd("insert.chart_area", "Area", "insert.chart_area", "chart_area", "", "Insert area chart", ["ChartType", "StandardItems"]),
                        cmd("insert.chart_scatter", "Scatter", "insert.chart_scatter", "chart_scatter", "", "Insert XY scatter chart", ["ChartType", "StandardItems"]),
                        cmd("insert.chart_gallery", "Chart Builder", "insert.chart_gallery", "chart_gallery", "", "Open full Chart Builder dialog", ["ChartGallery", "Microsoft.Office.Excel.ChartDesigner", "StandardItems"]),
                    ],
                },
                {
                    "id": "GroupSparklines",
                    "label": "Sparklines",
                    "commands": [
                        cmd("insert.sparkline_line", "Line", "insert.sparkline_line", "sparkline_line", "", "Insert Line sparklines", ["CreateSparklineGroupDlgStyle", "StandardItems"]),
                        cmd("insert.sparkline_column", "Column", "insert.sparkline_column", "sparkline_column", "", "Insert Column sparklines", ["CreateSparklineGroupDlgStyle", "StandardItems"]),
                        cmd("insert.sparkline_winloss", "Win/Loss", "insert.sparkline_winloss", "sparkline_winloss", "", "Insert Win/Loss sparklines", ["CreateSparklineGroupDlgStyle", "StandardItems"]),
                    ],
                },
                {
                    "id": "GroupFilters",
                    "label": "Filters",
                    "commands": [
                        cmd("insert.slicer", "Slicer", "insert.slicer", "slicer", "", "Insert PivotTable Slicer", ["MultipleSlicers", "StandardItems"]),
                    ],
                },
            ],
        },
        {
            "id": "TabPageLayout",
            "label": "Page Layout",
            "groups": [
                {
                    "id": "GroupPageSetup",
                    "label": "Page Setup",
                    "commands": [
                        cmd("layout.margins", "Margins", "layout.margins", "margins", "", "Set page margins", ["CommandWithMargin"]),
                        cmd("layout.orientation", "Orientation", "layout.orientation", "orientation", "", "Switch portrait or landscape", ["PageOrientationGalDS"]),
                        cmd("layout.size", "Size", "layout.size", "paper_size", "", "Choose paper size", ["CommandWithMargin"]),
                        cmd("layout.print_area", "Print Area", "layout.print_area", "print_area", "", "Set print area from selection", ["DataContext.IsIgnoringPrintArea"]),
                        cmd("layout.breaks", "Breaks", "layout.breaks", "breaks", "", "Insert or remove manual page break at active cell", ["InsertPageBreak"]),
                        cmd("layout.print_titles", "Print Titles", "layout.print_titles", "print_titles", "", "Set repeating rows or columns to print on every page", ["ScaleToFitOption"]),
                        cmd("layout.page_setup", "Page Setup", "layout.page_setup", "page_setup", "", "Open full Page Setup dialog", ["CustomScale", "ScaleToFitOption"]),
                    ],
                },
                {
                    "id": "GroupSheetOptions",
                    "label": "Sheet Options",
                    "commands": [
                        cmd("layout.gridlines", "View Gridlines", "view.toggle_gridlines", "gridlines", "", "Toggle gridline display", ["Microsoft.Excel.DataGrid"]),
                        cmd("layout.gridlines_print", "Print Gridlines", "layout.gridlines_print", "gridlines", "", "Toggle printing gridlines", ["Microsoft.Excel.DataGrid"]),
                        cmd("layout.headings", "View Headings", "view.toggle_headings", "headings", "", "Toggle row and column headings display", ["Heading", "LTRLayout"]),
                        cmd("layout.headings_print", "Print Headings", "layout.headings_print", "headings", "", "Toggle printing row and column headings", ["Heading", "LTRLayout"]),
                    ],
                },
            ],
        },
        {
            "id": "TabFormulas",
            "label": "Formulas",
            "groups": [
                {
                    "id": "GroupFunctionLibrary",
                    "label": "Function Library",
                    "commands": [
                        cmd("formulas.insert_fn", "Insert Function", "formula.insert_dialog", "insert_function", "Shift+F3", "Insert worksheet function", ["Microsoft.Office.Excel.FormulaEditorTaskpane"]),
                        cmd("formulas.autosum", "AutoSum", "formula.autosum", "autosum", "Alt+=", "Insert SUM function", ["BasicFormulasList", "MajorItems"]),
                    ],
                },
                {
                    "id": "GroupDefinedNames",
                    "label": "Defined Names",
                    "commands": [
                        cmd("formulas.name_manager", "Name Manager", "formula.name_manager", "name_manager", "Ctrl+F3", "Create, edit, delete and find all names used in the workbook", ["DisplayNameRange", "DisplayName"]),
                    ],
                },
                {
                    "id": "GroupFormulaAuditing",
                    "label": "Formula Auditing",
                    "commands": [
                        cmd("formulas.trace_precedents", "Trace Precedents", "formula.trace_precedents", "trace_precedents", "", "Show arrows that indicate which cells affect the value of the currently selected cell", ["IsTraceErrorLinkEnabled", "Arrow"]),
                        cmd("formulas.trace_dependents", "Trace Dependents", "formula.trace_dependents", "trace_dependents", "", "Show arrows that indicate which cells are affected by the value of the currently selected cell", ["TraceErrorLinkClicked", "ArrowButton"]),
                        cmd("formulas.remove_arrows", "Remove Arrows", "formula.remove_arrows", "remove_arrows", "", "Remove arrows drawn by Trace Precedents or Trace Dependents", ["Arrow"]),
                        cmd("formulas.show_formulas", "Show Formulas", "formula.show_formulas", "show_formulas", "Ctrl+~", "Display the formula in each cell instead of the resulting value", ["UseMonospaceFontForAllFormulas", "Formulas"]),
                        cmd("formulas.evaluate_formula", "Evaluate Formula", "formula.evaluate_formula", "evaluate_formula", "", "Launch the Evaluate Formula dialog to debug a formula step-by-step", ["EvalFmlaLinkClicked", "IsEvalFmlaLinkEnabled"]),
                    ],
                },
                {
                    "id": "GroupCalculation",
                    "label": "Calculation",
                    "commands": [
                        cmd("formulas.recalc_now", "Calculate Now", "formula.recalculate", "recalculate", "F9", "Recalculate workbook", ["BookCalcUpdateDde", "BookCalcPrecision"]),
                        cmd("formulas.calc_options", "Calculation Options", "formula.calc_options", "calc_options", "", "Switch Automatic / Manual calculation", ["CalcIter", "BookCalcUpdateDde"]),
                    ],
                },
            ],
        },
        {
            "id": "TabData",
            "label": "Data",
            "groups": [
                {
                    "id": "GroupSortFilter",
                    "label": "Sort & Filter",
                    "commands": [
                        cmd("data.sort_asc", "Sort A to Z", "data.sort_asc", "sort_asc", "", "Sort selection ascending", ["ItemSortingAndFiltering", "Microsoft.Excel.DataGrid"]),
                        cmd("data.sort_desc", "Sort Z to A", "data.sort_desc", "sort_desc", "", "Sort selection descending", ["ItemSortingAndFiltering"]),
                        cmd("data.sort_dialog", "Sort", "data.sort_dialog", "sort_dialog", "", "Custom multi-level sort dialog", ["#sortStyle", "ItemSortingAndFiltering"]),
                        cmd("data.filter", "Filter", "data.filter", "filter", "Ctrl+Shift+L", "Toggle column filters", ["FilterExecuteAction", "#AutoFilterDialogStyle"]),
                        cmd("data.filter_clear", "Clear", "data.filter_clear", "filter_clear", "", "Clear active AutoFilter criteria", ["ClearAllClick", "FilterExecuteAction"]),
                        cmd("data.filter_reapply", "Reapply", "data.filter_reapply", "filter_reapply", "", "Reapply active AutoFilter and Sort rules", ["FilterExecuteAction"]),
                    ],
                },
                {
                    "id": "GroupDataTools",
                    "label": "Data Tools",
                    "commands": [
                        cmd(
                            "data.text_to_columns",
                            "Text to Columns",
                            "data.text_to_columns",
                            "text_to_columns",
                            "",
                            "Split a single column of text into multiple columns",
                            ["Microsoft.Office.Excel.DataCleansingDesktop", "StandardItems"],
                        ),
                        cmd("data.flash_fill", "Flash Fill", "data.flash_fill", "flash_fill", "Ctrl+E", "Automatically fill values matching adjacent examples", ["ExpandToFillHoriz", "Microsoft.Office.Excel.DataCleansingDesktop"]),
                        cmd("data.remove_duplicates", "Remove Duplicates", "data.remove_duplicates", "remove_duplicates", "", "Delete duplicate rows from a range or table", ["IsDuplicateEnabled", "OnDuplicate"]),
                        cmd("data.data_validation", "Data Validation", "data.data_validation", "data_validation", "", "Pick from a list of rules to limit cell inputs", ["DataValidationDialog", "#DataValidationStyle"]),
                        cmd("data.circle_invalid", "Circle Invalid", "data.circle_invalid", "circle_invalid", "", "Circle cells containing invalid values", ["ErrChkDataValidation", "DataValidationEnabled"]),
                        cmd("data.goal_seek", "Goal Seek", "data.goal_seek", "goal_seek", "", "Find the input value that achieves a target formula result", ["CalcIter", "BookCalcUpdateDde"]),
                    ],
                },
                {
                    "id": "GroupOutline",
                    "label": "Outline",
                    "commands": [
                        cmd("data.group", "Group", "data.group", "group", "", "Group selected rows or columns into an outline level", ["ColGroup", "showOutlineRadioButton"]),
                        cmd("data.ungroup", "Ungroup", "data.ungroup", "ungroup", "", "Ungroup selected outline rows or columns", ["ColGroupExpanded", "showOutlineRadioButton"]),
                        cmd("data.subtotal", "Subtotal", "data.subtotal", "subtotal", "", "Automatically insert SUBTOTAL rows and outline levels", ["SubtotalDialog", "#SubtotalDialogStyle"]),
                    ],
                },
            ],
        },
        {
            "id": "TabReview",
            "label": "Review",
            "groups": [
                {
                    "id": "GroupComments",
                    "label": "Comments",
                    "commands": [
                        cmd("review.new_comment", "New Comment", "review.new_comment", "new_comment", "Shift+F2", "Add cell comment", ["CommentsandNotes", "excel_threadedComments"]),
                        cmd("review.edit_comment", "Edit", "review.edit_comment", "edit_comment", "", "Edit comment on active cell", ["CommentsNotes", "CommentsandNotes", "StandardItems"]),
                        cmd("review.delete_comment", "Delete", "review.delete_comment", "delete_comment", "", "Delete comment on active cell", ["HasComments", "StandardItems"]),
                        cmd("review.show_comments", "Show All", "review.show_comments", "show_comments", "", "Show or hide all cell comments", ["HasComments", "CommentsandNotes", "StandardItems"]),
                    ],
                },
                {
                    "id": "GroupProtect",
                    "label": "Protect",
                    "commands": [
                        cmd("review.protect_sheet", "Protect Sheet", "review.protect_sheet", "protect_sheet", "", "Protect active worksheet", ["ProtectSheetDialog", "TabProofCommentAnchor"]),
                        cmd("review.protect_workbook", "Protect Workbook", "review.protect_workbook", "protect_workbook", "", "Lock workbook structure and windows", ["ProtectSheetProtectionItem", "ProtectSheetDialog"]),
                        cmd("review.allow_edit_ranges", "Allow Edit Ranges", "review.allow_edit_ranges", "allow_edit_ranges", "", "Allow users to edit specific ranges on a protected sheet", ["AllowResize", "ProtectSheetDialog"]),
                    ],
                },
            ],
        },
        {
            "id": "TabView",
            "label": "View",
            "groups": [
                {
                    "id": "GroupWorkbookViews",
                    "label": "Workbook Views",
                    "commands": [
                        cmd("view.normal", "Normal", "view.normal", "view_normal", "", "Switch to Normal worksheet view", ["Normal"]),
                        cmd("view.page_break_preview", "Page Break Preview", "view.page_break_preview", "view_page_break", "", "Preview and drag page breaks", ["ViewSheetTipPageLayoutView", "Normal"]),
                        cmd("view.page_layout", "Page Layout", "view.page_layout", "view_page_layout", "", "Preview worksheet pages as printed", ["ViewSheetTipPageLayoutView"]),
                    ],
                },
                {
                    "id": "GroupShow",
                    "label": "Show",
                    "commands": [
                        cmd("view.gridlines", "Gridlines", "view.toggle_gridlines", "gridlines", "", "Show or hide gridlines", ["Microsoft.Excel.DataGrid"]),
                        cmd("view.formula_bar", "Formula Bar", "view.toggle_formula_bar", "formula_bar", "", "Show or hide formula bar", ["InGridEditMatchFmlabar"]),
                        cmd("view.headings", "Headings", "view.toggle_headings", "headings", "", "Show or hide row/column headings", ["LTRLayout"]),
                    ],
                },
                {
                    "id": "GroupWindow",
                    "label": "Window",
                    "commands": [
                        cmd("view.freeze_panes", "Freeze Panes", "view.freeze_panes", "freeze_panes", "", "Freeze rows and columns above/left of active cell", ["SplitterVisible", "SplitButtonDropdown"]),
                        cmd("view.unfreeze_panes", "Unfreeze", "view.unfreeze_panes", "unfreeze_panes", "", "Unfreeze frozen panes", ["SplitterVisible", "SplitButtonDropdown"]),
                        cmd("view.split", "Split", "view.split", "split", "", "Split window panes at active cell", ["SplitterVisible", "SplitButtonDropdown"]),
                    ],
                },
                {
                    "id": "GroupZoom",
                    "label": "Zoom",
                    "commands": [
                        cmd("view.zoom_100", "100%", "view.zoom_100", "zoom_100", "", "Reset zoom to 100%", ["ZoomScaleDialog"]),
                    ],
                },
            ],
        },
        {
            "id": "TabHelp",
            "label": "Help",
            "groups": [
                {
                    "id": "GroupHelp",
                    "label": "Help",
                    "commands": [
                        cmd("help.help", "Help", "help.open", "help", "F1", "Show HMS-ECELL Help", ["HelpCommand", "HelpExecuteAction"]),
                        cmd("help.shortcuts", "Shortcuts", "help.shortcuts", "shortcuts", "", "Keyboard shortcut reference", ["FunctionHelpTooltip", "HelpText"]),
                        cmd("help.about", "About", "help.about", "about", "", "About HMS-ECELL", ["AboutXL", "HelpCommand"]),
                    ],
                },
            ],
        },
        {
            "id": "TabDeveloper",
            "label": "Developer",
            "groups": [
                {
                    "id": "GroupCode",
                    "label": "Code",
                    "commands": [
                        cmd(
                            "developer.automation",
                            "Macros / Automation",
                            "developer.automation",
                            "macro_console",
                            "Alt+F8",
                            "Open Python Automation Console & Macro Runner",
                            ["MacroOnAction", "EnableDevTools"],
                        ),
                        cmd(
                            "developer.record_macro",
                            "Record Macro",
                            "developer.record_macro",
                            "record_macro",
                            "",
                            "Record workbook actions into a runnable Python macro script",
                            ["MacroOnAction", "MacroGetContent", "EnableDevTools"],
                        ),
                        cmd(
                            "developer.vba_inspector",
                            "Visual Basic",
                            "developer.vba_inspector",
                            "vba_inspector",
                            "Alt+F11",
                            "Inspect xl/vbaProject.bin modules and evaluate sandboxed VBA UDFs",
                            ["HasMacrosOrVbaCode", "CoupledVBASettingCategory", "IsDevmodeSet"],
                        ),
                    ],
                },
                {
                    "id": "GroupAddIns",
                    "label": "Add-ins",
                    "commands": [
                        cmd(
                            "developer.xll_manager",
                            "Excel / XLL Add-Ins",
                            "developer.xll_manager",
                            "xll_manager",
                            "",
                            "Load, inspect, and unload native 64-bit .xll / .dll add-ins",
                            ["AddInManager", "Addins", "COMAddIns"],
                        ),
                    ],
                },
                {
                    "id": "GroupPerformance",
                    "label": "Performance",
                    "commands": [
                        cmd(
                            "developer.perf_stats",
                            "Recalc Diagnostics",
                            "developer.perf_stats",
                            "perf_stats",
                            "",
                            "Inspect parallel recalculation diagnostics and thread metrics",
                            ["CalcMTREnabled", "OneCalculationCompleted", "CalcIter"],
                        ),
                    ],
                },
            ],
        },
    ]

    contextual_tabs = [
        {
            "id": "TabTableDesign",
            "label": "Table Design",
            "groups": [
                {
                    "id": "GroupProperties",
                    "label": "Properties",
                    "commands": [
                        cmd("table.rename", "Table Name", "table.rename", "table", "", "Rename or inspect active Excel Table", ["#ImplicitTableDialogStyle", "CreateTableWithName"]),
                        cmd("table.resize", "Resize Table", "table.resize", "table_resize", "", "Resize active Excel Table bounds", ["#ResizeTableDialogStyle", "CreateTable"]),
                    ],
                },
                {
                    "id": "GroupTools",
                    "label": "Tools",
                    "commands": [
                        cmd("table.remove_duplicates", "Remove Duplicates", "data.remove_duplicates", "remove_duplicates", "", "Remove duplicate rows in active table", ["IsDuplicateEnabled", "OnDuplicate"]),
                        cmd("table.convert_to_range", "Convert to Range", "table.convert_to_range", "convert_to_range", "", "Convert active table to normal range keeping styles", ["ConvertExplainDetail", "#ImplicitTableDialogStyle"]),
                    ],
                },
                {
                    "id": "GroupTableStyleOptions",
                    "label": "Table Style Options",
                    "commands": [
                        cmd("table.header_row", "Header Row", "table.toggle_header", "table_header", "", "Show or hide table header row", ["GroupHeader", "StandardItems"]),
                        cmd("table.total_row", "Total Row", "table.toggle_totals", "table_total_row", "", "Show or hide table total row", ["SubtotalDialog", "StandardItems"]),
                        cmd("table.banded_rows", "Banded Rows", "table.toggle_banded_rows", "table_banded_rows", "", "Alternate row shading in table", ["Microsoft.Excel.DataGrid", "StandardItems"]),
                        cmd("table.first_column", "First Column", "table.toggle_first_col", "table_first_col", "", "Highlight first column formatting", ["StandardItems"]),
                        cmd("table.last_column", "Last Column", "table.toggle_last_col", "table_last_col", "", "Highlight last column formatting", ["StandardItems"]),
                    ],
                },
                {
                    "id": "GroupTableStyles",
                    "label": "Table Styles",
                    "commands": [
                        cmd("table.style_gallery", "Table Style", "table.cycle_style", "table_style", "", "Choose table visual style", ["#styleListView", "StandardItems"]),
                    ],
                },
            ],
        },
        {
            "id": "TabChartDesign",
            "label": "Chart Design",
            "groups": [
                {
                    "id": "GroupChartLayout",
                    "label": "Chart Layout",
                    "commands": [
                        cmd("chart.edit_dialog", "Chart Builder", "chart.edit_dialog", "chart_gallery", "", "Edit selected chart series, axes, and style", ["ChartGallery", "StandardItems"]),
                        cmd("chart.switch_row_col", "Switch Row/Col", "chart.switch_row_col", "switch_row_col", "", "Swap row and column orientation", ["CategorySwitcher", "StandardItems"]),
                        cmd("chart.change_type", "Change Type", "chart.change_type", "chart_column", "", "Change chart visualization type", ["ChartType", "StandardItems"]),
                    ],
                },
                {
                    "id": "GroupChartElements",
                    "label": "Elements",
                    "commands": [
                        cmd("chart.toggle_legend", "Legend", "chart.toggle_legend", "chart_legend", "", "Show or hide chart legend", ["DisplayForChart", "StandardItems"]),
                        cmd("chart.add_trendline", "Trendline", "chart.add_trendline", "chart_trendline", "", "Toggle linear trendline on primary series", ["Microsoft.Office.Excel.ChartDesigner", "StandardItems"]),
                    ],
                },
                {
                    "id": "GroupChartArrange",
                    "label": "Arrange",
                    "commands": [
                        cmd("chart.bring_front", "Bring Front", "chart.bring_front", "bring_front", "", "Bring selected drawing or chart to front", ["FormatObjectGroupBox", "StandardItems"]),
                        cmd("chart.send_back", "Send Back", "chart.send_back", "send_back", "", "Send selected drawing or chart to back", ["FormatObjectGroupBox", "StandardItems"]),
                        cmd("chart.delete", "Delete", "chart.delete", "delete_obj", "", "Delete selected chart or drawing", ["DeleteCondition", "StandardItems"]),
                    ],
                },
            ],
        },
        {
            "id": "TabPivotAnalyze",
            "label": "PivotTable Analyze",
            "groups": [
                {
                    "id": "GroupPivotActions",
                    "label": "PivotTable",
                    "commands": [
                        cmd("pivot.builder", "Field List", "pivot.builder", "pivot_table", "", "Open PivotTable Fields & Builder pane", ["FieldListGroupBox", "StandardItems"]),
                        cmd("pivot.refresh", "Refresh", "pivot.refresh", "refresh_pivot", "", "Refresh active PivotTable", ["AutoPivotDialog", "StandardItems"]),
                        cmd("pivot.refresh_all", "Refresh All", "pivot.refresh_all", "refresh_all", "", "Refresh all PivotTables in workbook", ["AutoPivotDialog", "StandardItems"]),
                        cmd("pivot.insert_slicer", "Insert Slicer", "pivot.insert_slicer", "slicer", "", "Insert interactive Slicer for active PivotTable", ["MultipleSlicers", "StandardItems"]),
                    ],
                },
                {
                    "id": "GroupPivotTotals",
                    "label": "Totals",
                    "commands": [
                        cmd("pivot.toggle_row_totals", "Row Totals", "pivot.toggle_row_totals", "row_totals", "", "Toggle row grand totals", ["GrandTotalsSelected", "StandardItems"]),
                        cmd("pivot.toggle_col_totals", "Col Totals", "pivot.toggle_col_totals", "col_totals", "", "Toggle column grand totals", ["GrandTotalsSelected", "StandardItems"]),
                        cmd("pivot.delete", "Delete Pivot", "pivot.delete", "delete_obj", "", "Delete active PivotTable", ["DeleteCondition", "StandardItems"]),
                    ],
                },
            ],
        },
        {
            "id": "TabObjectFormat",
            "label": "Shape Format",
            "groups": [
                {
                    "id": "GroupObjectStyles",
                    "label": "Shape Styles",
                    "commands": [
                        cmd("object.fill", "Shape Fill", "object.fill", "shape_fill", "", "Fill the selected shape with a color", ["FormatObjectGroupBox", "StandardItems"]),
                        cmd("object.outline", "Shape Outline", "object.outline", "shape_outline", "", "Color, weight, dashes and arrows of the outline", ["FormatObjectGroupBox", "StandardItems"]),
                        cmd("object.effects", "Effects", "object.effects", "shape_effects", "", "Shadow, reflection, glow and soft edges", ["FormatObjectGroupBox", "StandardItems"]),
                        cmd("object.change_shape", "Change Shape", "object.change_shape", "shapes", "", "Give the shape or picture another outline", ["FormatObjectGroupBox", "StandardItems"]),
                    ],
                },
                {
                    "id": "GroupObjectPicture",
                    "label": "Picture",
                    "commands": [
                        cmd("object.corrections", "Corrections", "object.corrections", "pic_corrections", "", "Brightness and contrast of the picture", ["FormatObjectGroupBox", "StandardItems"]),
                        cmd("object.recolor", "Color", "object.recolor", "pic_recolor", "", "Recolor the picture or make one color transparent", ["FormatObjectGroupBox", "StandardItems"]),
                        cmd("object.transparency", "Transparency", "object.transparency", "pic_transparency", "", "Let the cells show through the picture", ["FormatObjectGroupBox", "StandardItems"]),
                        cmd("object.crop", "Crop", "object.crop", "pic_crop", "", "Cut off the edges of the picture", ["FormatObjectGroupBox", "StandardItems"]),
                        cmd("object.reset", "Reset Picture", "object.reset", "pic_reset", "", "Undo every change made to the picture", ["FormatObjectGroupBox", "StandardItems"]),
                    ],
                },
                {
                    "id": "GroupObjectArrange",
                    "label": "Arrange",
                    "commands": [
                        cmd("object.front", "Bring Front", "object.front", "bring_front", "", "Bring the object to the front", ["FormatObjectGroupBox", "StandardItems"]),
                        cmd("object.back", "Send Back", "object.back", "send_back", "", "Send the object to the back", ["FormatObjectGroupBox", "StandardItems"]),
                        cmd("object.rotate", "Rotate", "object.rotate", "rotate_obj", "", "Rotate or flip the object", ["FormatObjectGroupBox", "StandardItems"]),
                        cmd("object.snap", "Snap", "object.snap", "snap_obj", "", "Guides, connection points and cell edges that catch while dragging", ["FormatObjectGroupBox", "StandardItems"]),
                    ],
                },
                {
                    "id": "GroupObjectSize",
                    "label": "Size",
                    "commands": [
                        cmd("object.format", "Format Object", "object.format", "format_obj", "", "Exact size, rotation and text of the object", ["FormatObjectGroupBox", "StandardItems"]),
                        cmd("object.delete", "Delete", "object.delete", "delete_obj", "", "Delete the object", ["FormatObjectGroupBox", "StandardItems"]),
                    ],
                },
            ],
        },
    ]

    return {
        "source": "Office16 NUB UIFILE + Ribbon command map",
        "app_icon": "resources/icons/excel_257.ico",
        "token_count": len(merged_tokens),
        "extracted_tokens": merged_tokens,
        "qat": qat,
        "tabs": tabs,
        "contextual_tabs": contextual_tabs,
    }


def _summarize_locale_1066(dll_path: Path) -> dict[str, Any]:
    pe = PeFile.open(dll_path)
    id_221 = pe.resources_by_type(221)
    id_998 = pe.resources_by_type(998)
    id_234 = pe.resources_by_type(234)
    sample_strings: list[str] = []
    if id_234:
        for match in _UTF16_STR_RE.findall(id_234[0].data[:8192]):
            text = match.decode("utf-16-le", errors="ignore").strip()
            if text and len(sample_strings) < 25:
                sample_strings.append(text)
    return {
        "path": str(dll_path),
        "resource_count": len(pe.iter_resources()),
        "id_221_count": len(id_221),
        "id_998_count": len(id_998),
        "id_234_count": len(id_234),
        "sample_strings": sample_strings,
    }


def extract_ui_specs(office_dir: Path | str, out_dir: Path | str) -> dict[str, Any]:
    """Extract UIFILE NUB structures and Ribbon command descriptors from Office16."""
    base_dir = Path(office_dir)
    if not base_dir.is_dir():
        raise FileNotFoundError(f"Office directory not found: {base_dir}")

    excel_exe = base_dir / "EXCEL.EXE"
    common_dll = base_dir / "XLINTL32.COMMON.DLL"
    vi_dll = base_dir / "1066" / "XLINTL32.DLL"

    if not excel_exe.is_file():
        raise FileNotFoundError(f"Excel binary not found: {excel_exe}")
    if not common_dll.is_file():
        raise FileNotFoundError(f"Common UI resource DLL not found: {common_dll}")

    target_dir = Path(out_dir)
    target_dir.mkdir(parents=True, exist_ok=True)

    excel_pe = PeFile.open(excel_exe)
    excel_uifiles = [_parse_nub_uifile(entry) for entry in excel_pe.resources_by_type("UIFILE")]

    common_pe = PeFile.open(common_dll)
    common_uifiles = [_parse_nub_uifile(entry) for entry in common_pe.resources_by_type("UIFILE")]

    excel_tokens = sorted({tok for item in excel_uifiles for tok in item["tokens"]})
    common_tokens = sorted({tok for item in common_uifiles for tok in item["tokens"]})

    sources: dict[str, Any] = {
        "EXCEL.EXE": {
            "path": str(excel_exe),
            "resource_count": len(excel_pe.iter_resources()),
            "uifile_count": len(excel_uifiles),
            "unique_token_count": len(excel_tokens),
            "entries": excel_uifiles,
        },
        "XLINTL32.COMMON.DLL": {
            "path": str(common_dll),
            "resource_count": len(common_pe.iter_resources()),
            "uifile_count": len(common_uifiles),
            "id_998_count": len(common_pe.resources_by_type(998)),
            "bitmap_count": len(common_pe.resources_by_type(2)),
            "unique_token_count": len(common_tokens),
            "entries": common_uifiles,
        },
    }
    if vi_dll.is_file():
        sources["1066/XLINTL32.DLL"] = _summarize_locale_1066(vi_dll)

    uifile_index_payload = {
        "office_dir": str(base_dir),
        "sources": sources,
    }
    ribbon_payload = _build_ribbon_spec(excel_tokens, common_tokens)

    (target_dir / "ui_uifile_index.json").write_text(
        json.dumps(uifile_index_payload, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    (target_dir / "ribbon_commands.json").write_text(
        json.dumps(ribbon_payload, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    return uifile_index_payload
