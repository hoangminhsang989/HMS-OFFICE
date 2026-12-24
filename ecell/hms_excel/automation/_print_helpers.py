"""Shared COM Print / PrintPreview / ExportAsFixedFormat helpers for Worksheet and Workbook."""

from __future__ import annotations

from contextlib import contextmanager
import os
from pathlib import Path
from typing import TYPE_CHECKING, Any, Iterator

from ._helpers import format_cell_a1

if TYPE_CHECKING:
    from hms_excel.bridge import WorkbookBridge


def _ensure_qt_app() -> Any:
    from PySide6.QtWidgets import QApplication

    app = QApplication.instance()
    if app is None:
        app = QApplication(["hms-ecell"])
    return app


def _is_headless_or_test() -> bool:
    return (
        os.environ.get("QT_QPA_PLATFORM") == "offscreen"
        or bool(os.environ.get("PYTEST_CURRENT_TEST"))
    )


def _normalize_fixed_format_type(fmt_type: int | str) -> int:
    if isinstance(fmt_type, str):
        low = fmt_type.strip().lower()
        if low in ("0", "pdf", "xltypepdf"):
            return 0
        if low in ("1", "xps", "xltypexps"):
            raise NotImplementedError(
                "xlTypeXPS is not supported by HMS-ECELL; use xlTypePDF (0)."
            )
        raise ValueError(f"Unsupported fixed format Type: {fmt_type!r}")
    code = int(fmt_type)
    if code == 0:
        return 0
    if code == 1:
        raise NotImplementedError(
            "xlTypeXPS is not supported by HMS-ECELL; use xlTypePDF (0)."
        )
    raise ValueError(f"Unsupported fixed format Type: {fmt_type!r}")


def _resolve_quality_dpi(quality: int | str) -> int:
    if isinstance(quality, str):
        low = quality.strip().lower()
        if low in ("1", "minimum", "xlqualityminimum"):
            return 96
        return 150
    return 96 if int(quality) == 1 else 150


@contextmanager
def _ignore_print_areas_context(
    bridge: WorkbookBridge,
    sheets: list[str],
    ignore: bool,
) -> Iterator[None]:
    if not ignore:
        yield
        return
    saved: list[tuple[str, str]] = []
    was_dirty = bool(bridge.is_dirty)
    for sheet_name in sheets:
        areas = bridge.get_print_area(sheet=sheet_name)
        if areas:
            a1 = ",".join(
                f"{format_cell_a1(r0, c0)}:{format_cell_a1(r1, c1)}"
                for r0, c0, r1, c1 in areas
            )
            saved.append((sheet_name, a1))
            bridge.set_print_area("", sheet=sheet_name)
    try:
        yield
    finally:
        if saved:
            for sheet_name, a1 in saved:
                bridge.set_print_area(a1, sheet=sheet_name)
            bridge._set_dirty(was_dirty)


def _resolve_target_sheets(
    bridge: WorkbookBridge,
    *,
    sheets: list[str] | None,
    print_what: str,
) -> list[str]:
    if sheets is not None:
        return list(sheets)
    if print_what == "workbook":
        return bridge.visible_sheet_names()
    return [bridge.active_sheet_name]


def _select_printer_by_name(active_printer: str | None) -> Any:
    from PySide6.QtPrintSupport import QPrinter, QPrinterInfo

    if active_printer and str(active_printer).strip():
        raw = str(active_printer).strip()
        # Excel VBA ActivePrinter strings often look like "HP LaserJet on Ne02:".
        cand = raw.rsplit(" on ", 1)[0].strip() if " on " in raw else raw
        avail = QPrinterInfo.availablePrinters()
        for info in avail:
            if info.printerName().lower() in (raw.lower(), cand.lower()):
                return QPrinter(info, QPrinter.PrinterMode.HighResolution)
        info = QPrinterInfo.printerInfo(cand)
        if not info.isNull():
            return QPrinter(info, QPrinter.PrinterMode.HighResolution)
    return QPrinter(QPrinter.PrinterMode.HighResolution)


def com_export_as_fixed_format(
    bridge: WorkbookBridge,
    *,
    sheets: list[str] | None,
    print_what: str,
    Type: int | str = 0,  # noqa: N803
    Filename: str | Path | None = None,  # noqa: N803
    Quality: int | str = 0,  # noqa: N803
    IncludeDocProperties: bool = True,  # noqa: N803
    IgnorePrintAreas: bool = False,  # noqa: N803
    From: int | None = None,  # noqa: N803
    To: int | None = None,  # noqa: N803
    OpenAfterPublish: bool = False,  # noqa: N803
    FixedFormatExtClassPtr: Any = None,  # noqa: N803
) -> None:
    """Export sheet(s) or workbook to PDF using HMS-ECELL print pagination."""
    del IncludeDocProperties, FixedFormatExtClassPtr
    _normalize_fixed_format_type(Type)
    if Filename is None or not str(Filename).strip():
        raise ValueError("Filename is required for ExportAsFixedFormat")
    out = Path(str(Filename).strip())
    if not out.suffix:
        out = out.with_suffix(".pdf")
    out.parent.mkdir(parents=True, exist_ok=True)

    _ensure_qt_app()
    from hms_excel.ui.print_engine import export_workbook_pdf

    dpi = _resolve_quality_dpi(Quality)
    from_p = int(From) if From is not None else None
    to_p = int(To) if To is not None else None
    target_sheets = _resolve_target_sheets(
        bridge, sheets=sheets, print_what=print_what
    )

    with _ignore_print_areas_context(bridge, target_sheets, bool(IgnorePrintAreas)):
        export_workbook_pdf(
            bridge,
            out,
            sheets=sheets,
            resolution_dpi=dpi,
            print_what=print_what,
            from_page=from_p,
            to_page=to_p,
        )

    if OpenAfterPublish and not _is_headless_or_test():
        try:
            os.startfile(str(out))  # type: ignore[attr-defined]
        except Exception:
            pass


def com_print_preview(
    bridge: WorkbookBridge,
    *,
    sheet: str | None = None,
    EnableChanges: bool = True,  # noqa: N803
) -> None:
    """Open Print Preview modal in interactive GUI mode, or return cleanly headless."""
    del EnableChanges
    if _is_headless_or_test():
        return
    from PySide6.QtWidgets import QApplication

    if QApplication.instance() is None:
        return
    from hms_excel.ui.dialogs.print_preview_dialog import PrintPreviewDialog

    dlg = PrintPreviewDialog(bridge, sheet=sheet)
    dlg.exec()


def com_print_out(
    bridge: WorkbookBridge,
    *,
    sheets: list[str] | None,
    print_what: str,
    From: int | None = None,  # noqa: N803
    To: int | None = None,  # noqa: N803
    Copies: int = 1,  # noqa: N803
    Preview: bool = False,  # noqa: N803
    ActivePrinter: str | None = None,  # noqa: N803
    PrintToFile: bool = False,  # noqa: N803
    Collate: bool = True,  # noqa: N803
    PrToFileName: str | Path | None = None,  # noqa: N803
    IgnorePrintAreas: bool = False,  # noqa: N803
) -> None:
    """Print sheet(s) or workbook to a printer, file (PDF), or Print Preview."""
    if Preview:
        preview_sheet = sheets[0] if sheets and len(sheets) == 1 else None
        com_print_preview(bridge, sheet=preview_sheet, EnableChanges=True)
        return

    _ensure_qt_app()
    from PySide6.QtPrintSupport import QPrinter
    from hms_excel.ui.print_engine import render_print_job_to_printer

    if PrintToFile:
        if PrToFileName is None or not str(PrToFileName).strip():
            raise ValueError("PrToFileName is required when PrintToFile=True")
        out = Path(str(PrToFileName).strip())
        if not out.suffix:
            out = out.with_suffix(".pdf")
        out.parent.mkdir(parents=True, exist_ok=True)
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
        printer.setOutputFileName(str(out))
    else:
        printer = _select_printer_by_name(ActivePrinter)

    printer.setFullPage(True)
    printer.setCopyCount(max(1, int(Copies or 1)))
    printer.setCollateCopies(bool(Collate))

    from_p = int(From) if From is not None else None
    to_p = int(To) if To is not None else None
    if from_p is not None or to_p is not None:
        printer.setPrintRange(QPrinter.PrintRange.PageRange)
        lo = max(1, from_p if from_p is not None else 1)
        hi = max(lo, to_p if to_p is not None else 999999)
        printer.setFromTo(lo, hi)

    target_sheets = _resolve_target_sheets(
        bridge, sheets=sheets, print_what=print_what
    )
    with _ignore_print_areas_context(bridge, target_sheets, bool(IgnorePrintAreas)):
        render_print_job_to_printer(
            printer,
            bridge,
            print_what=print_what,
            sheets=sheets,
            from_page=from_p,
            to_page=to_p,
            respect_printer_layout=False,
        )
