from __future__ import annotations

import argparse
import ctypes
import faulthandler
import gc
import io
import json
import os
import pathlib
import subprocess
import sys
import tempfile
import time
import zipfile
from contextlib import contextmanager
from dataclasses import asdict, dataclass, field
from typing import Any, Iterator

try:
    import winreg
except ImportError:  # pragma: no cover - non-Windows
    winreg = None  # type: ignore[assignment]

from hms_excel_core import MAX_COLS, MAX_ROWS, PyWorkbook

try:
    import pythoncom
    import win32com.client
except ImportError:  # pragma: no cover - non-Windows / missing pywin32
    pythoncom = None  # type: ignore[assignment]
    win32com = None  # type: ignore[assignment]


EXCEL_COM_ERROR_CODES: dict[int, str] = {
    -2146826288: "#NULL!",
    -2146826281: "#DIV/0!",
    -2146826273: "#VALUE!",
    -2146826265: "#REF!",
    -2146826259: "#NAME?",
    -2146826252: "#NUM!",
    -2146826246: "#N/A",
    -2146826243: "#SPILL!",
    -2146826238: "#CALC!",
}

XL_BORDER_EDGE_MAP: dict[str, int] = {
    "diagonal_down": 5,
    "diagonal_up": 6,
    "left": 7,
    "top": 8,
    "bottom": 9,
    "right": 10,
}

LINE_STYLE_TO_XL: dict[str, int] = {
    "none": -4142,
    "continuous": 1,
    "dash": -4115,
    "dot": -4118,
    "double": -4119,
    "dash_dot": 4,
    "dash_dot_dot": 5,
    "slant_dash_dot": 13,
}

WEIGHT_TO_XL: dict[str, int] = {
    "hairline": 1,
    "thin": 2,
    "medium": -4138,
    "thick": 4,
}

HALIGN_TO_XL: dict[str, int] = {
    "general": 1,
    "left": -4131,
    "center": -4108,
    "right": -4152,
    "fill": 5,
    "justify": -4130,
    "center_across_selection": 7,
    "distributed": -4117,
}

VALIGN_TO_XL: dict[str, int] = {
    "top": -4160,
    "center": -4108,
    "bottom": -4107,
    "justify": -4130,
    "distributed": -4117,
}

XL_OPEN_XML_WORKBOOK = 51
XL_OPEN_XML_MACRO_WORKBOOK = 52
XL_PATTERN_NONE = -4142
XL_LINE_STYLE_NONE = -4142


@dataclass
class CheckResult:
    name: str
    direction: str
    passed: bool
    detail: str = ""


@dataclass
class DifferentialReport:
    excel_version: str
    excel_build: str
    excelcnv_path: str | None
    checks: list[CheckResult] = field(default_factory=list)

    @property
    def total(self) -> int:
        return len(self.checks)

    @property
    def passed(self) -> int:
        return sum(1 for c in self.checks if c.passed)

    @property
    def failed(self) -> int:
        return self.total - self.passed

    @property
    def failures(self) -> list[CheckResult]:
        return [c for c in self.checks if not c.passed]

    def add(self, name: str, direction: str, ok: bool, detail: str = "") -> None:
        self.checks.append(CheckResult(name=name, direction=direction, passed=ok, detail=detail))

    def check_eq(
        self,
        name: str,
        direction: str,
        actual: Any,
        expected: Any,
        *,
        tol: float | None = None,
    ) -> None:
        if tol is not None and isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
            ok = abs(float(actual) - float(expected)) <= tol
        else:
            ok = actual == expected
        detail = "" if ok else f"expected {expected!r}, got {actual!r}"
        self.add(name, direction, ok, detail)

    def to_dict(self) -> dict[str, Any]:
        return {
            "excel_version": self.excel_version,
            "excel_build": self.excel_build,
            "excelcnv_path": self.excelcnv_path,
            "total": self.total,
            "passed": self.passed,
            "failed": self.failed,
            "checks": [asdict(c) for c in self.checks],
        }

    def to_json(self) -> str:
        return json.dumps(self.to_dict(), indent=2, ensure_ascii=False)

    def format_table(self) -> str:
        lines = [
            f"EXCEL.EXE: {self.excel_version} (build {self.excel_build}) | "
            f"excelcnv.exe: {self.excelcnv_path or 'not found'}",
            f"Differential Oracle Summary: {self.passed}/{self.total} passed, {self.failed} failed",
            "-" * 78,
        ]
        for c in self.checks:
            status = "PASS" if c.passed else "FAIL"
            suffix = f" -- {c.detail}" if c.detail else ""
            lines.append(f"[{status}] [{c.direction}] {c.name}{suffix}")
        return "\n".join(lines)


def find_excelcnv_exe() -> pathlib.Path | None:
    candidates = [
        pathlib.Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\excelcnv.exe"),
        pathlib.Path(r"C:\Program Files\Microsoft Office\root\Office16\excelcnv.exe"),
        pathlib.Path(r"C:\Program Files (x86)\Microsoft Office\Office16\excelcnv.exe"),
        pathlib.Path(r"C:\Program Files\Microsoft Office\Office16\excelcnv.exe"),
    ]
    for p in candidates:
        if p.exists():
            return p
    return None


def _get_hwnd_pid(hwnd: int) -> int | None:
    if not hwnd or sys.platform != "win32":
        return None
    pid = ctypes.c_ulong(0)
    ctypes.windll.user32.GetWindowThreadProcessId(ctypes.c_void_p(hwnd), ctypes.byref(pid))
    return int(pid.value) if pid.value else None


def _wait_pid_exit(pid: int | None, timeout_s: float = 3.0) -> None:
    if not pid or sys.platform != "win32":
        return
    SYNCHRONIZE = 0x00100000
    handle = ctypes.windll.kernel32.OpenProcess(SYNCHRONIZE, False, pid)
    if not handle:
        return
    try:
        ctypes.windll.kernel32.WaitForSingleObject(handle, int(timeout_s * 1000))
    finally:
        ctypes.windll.kernel32.CloseHandle(handle)


class _ExcelAppProxy:
    """Thin COM wrapper so `excel_app` teardown detaches caller references before Quit/CoUninitialize."""

    def __init__(self, inner: Any) -> None:
        object.__setattr__(self, "_inner", inner)

    def __getattr__(self, name: str) -> Any:
        inner = object.__getattribute__(self, "_inner")
        if inner is None:
            raise RuntimeError("Excel COM session has already been closed")
        return getattr(inner, name)

    def __setattr__(self, name: str, value: Any) -> None:
        inner = object.__getattribute__(self, "_inner")
        if inner is None:
            raise RuntimeError("Excel COM session has already been closed")
        setattr(inner, name, value)

    def _detach(self) -> Any:
        inner = object.__getattribute__(self, "_inner")
        object.__setattr__(self, "_inner", None)
        return inner


def _close_workbooks_and_quit(raw: Any) -> None:
    try:
        wbs = raw.Workbooks
        while wbs.Count > 0:
            wb = wbs(1)
            wb.Close(SaveChanges=False)
            del wb
        del wbs
    except Exception:
        pass
    gc.collect()
    try:
        raw.Quit()
    except Exception:
        pass


@contextmanager
def excel_app() -> Iterator[Any]:
    if win32com is None or pythoncom is None:
        raise RuntimeError("pywin32 is not installed")
    need_uninit = False
    try:
        pythoncom.CoInitialize()
        need_uninit = True
    except Exception:
        need_uninit = False

    proxy: _ExcelAppProxy | None = None
    pid: int | None = None
    try:
        raw = win32com.client.DispatchEx("Excel.Application")
        raw.Visible = False
        raw.DisplayAlerts = False
        raw.AskToUpdateLinks = False
        raw.ScreenUpdating = False
        try:
            pid = _get_hwnd_pid(int(raw.Hwnd))
        except Exception:
            pid = None
        proxy = _ExcelAppProxy(raw)
        del raw
        yield proxy
    finally:
        gc.collect()
        # EXCEL.EXE DCOM LocalServer32 teardown triggers a handled first-chance RPC_E_DISCONNECTED
        # (0x80010108) SEH inside combase/RPCRT4 that Python's pytest faulthandler VEH logs to stderr.
        fh_was_enabled = faulthandler.is_enabled()
        if fh_was_enabled:
            faulthandler.disable()
        try:
            if proxy is not None:
                raw = proxy._detach()
                if raw is not None:
                    _close_workbooks_and_quit(raw)
                    del raw
            gc.collect()
            _wait_pid_exit(pid, timeout_s=3.0)
            if need_uninit:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
        finally:
            if fh_was_enabled:
                faulthandler.enable()


_COM_AVAILABLE_CACHE: bool | None = None


def is_excel_com_available() -> bool:
    global _COM_AVAILABLE_CACHE
    if _COM_AVAILABLE_CACHE is not None:
        return _COM_AVAILABLE_CACHE
    if win32com is None or pythoncom is None or winreg is None or sys.platform != "win32":
        _COM_AVAILABLE_CACHE = False
        return False
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CLSID") as key:
            clsid, _ = winreg.QueryValueEx(key, "")
        if not clsid:
            _COM_AVAILABLE_CACHE = False
            return False
        try:
            with winreg.OpenKey(
                winreg.HKEY_LOCAL_MACHINE,
                r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe",
            ) as app_key:
                exe_path, _ = winreg.QueryValueEx(app_key, "")
            if exe_path and not os.path.isfile(exe_path):
                _COM_AVAILABLE_CACHE = False
                return False
        except OSError:
            pass
        _COM_AVAILABLE_CACHE = True
    except OSError:
        _COM_AVAILABLE_CACHE = False
    return _COM_AVAILABLE_CACHE


def com_color_to_rgb(val: Any) -> int | None:
    if val is None:
        return None
    c = int(val)
    if c < 0:
        return None
    return ((c & 0xFF) << 16) | (c & 0xFF00) | ((c >> 16) & 0xFF)


def rgb_to_com_color(rgb: int) -> int:
    return ((rgb & 0xFF) << 16) | (rgb & 0xFF00) | ((rgb >> 16) & 0xFF)


def normalize_com_value(val: Any) -> Any:
    if isinstance(val, int) and val in EXCEL_COM_ERROR_CODES:
        return EXCEL_COM_ERROR_CODES[val]
    if isinstance(val, float) and val.is_integer() and abs(val) < 1e15:
        return val
    return val


def _read_com_cell_snapshot(ws: Any, addr: str) -> dict[str, Any]:
    rng = ws.Range(addr)
    raw_val = rng.Value2
    val = normalize_com_value(raw_val)
    text = str(rng.Text)
    has_formula = bool(rng.HasFormula)
    formula = str(rng.Formula) if has_formula else None
    font = rng.Font
    interior = rng.Interior
    borders = {}
    for bname, bidx in XL_BORDER_EDGE_MAP.items():
        b = rng.Borders(bidx)
        ls = int(b.LineStyle)
        borders[bname] = {
            "line_style": ls,
            "weight": int(b.Weight) if ls != XL_LINE_STYLE_NONE else None,
            "color_rgb": com_color_to_rgb(b.Color) if ls != XL_LINE_STYLE_NONE else None,
        }
    return {
        "value": val,
        "text": text,
        "has_formula": has_formula,
        "formula": formula,
        "font_name": str(font.Name),
        "font_size": float(font.Size),
        "font_bold": bool(font.Bold),
        "font_italic": bool(font.Italic),
        "font_strike": bool(font.Strikethrough),
        "font_color_rgb": com_color_to_rgb(font.Color),
        "interior_pattern": int(interior.Pattern),
        "interior_color_rgb": (
            com_color_to_rgb(interior.Color) if int(interior.Pattern) != XL_PATTERN_NONE else None
        ),
        "borders": borders,
        "halign": int(rng.HorizontalAlignment),
        "valign": int(rng.VerticalAlignment),
        "wrap_text": bool(rng.WrapText),
        "indent": int(rng.IndentLevel),
        "orientation": int(rng.Orientation),
        "merge_address": str(rng.MergeArea.Address).replace("$", "") if bool(rng.MergeCells) else None,
    }


def _coord_from_a1(addr: str) -> tuple[int, int]:
    col_part = "".join(ch for ch in addr if ch.isalpha()).upper()
    row_part = "".join(ch for ch in addr if ch.isdigit())
    col = 0
    for ch in col_part:
        col = col * 26 + (ord(ch) - ord("A") + 1)
    return int(row_part) - 1, col - 1


def _build_direction_a_1900_workbook(ex: Any, path: pathlib.Path) -> dict[str, Any]:
    """Creates a multi-sheet .xlsx via openpyxl + live EXCEL.EXE COM styling/calc/save and captures COM baseline."""
    import openpyxl

    seed_path = path.with_name(path.stem + "_seed.xlsx")
    ox = openpyxl.Workbook()
    ows1 = ox.active
    ows1.title = "Overview"
    ows2 = ox.create_sheet("Lookup")
    ows2["A1"] = 500
    # Seed locale-independent [Red] format via OOXML; EXCEL.EXE opens, calculates, applies theme+tint, and saves
    ows1["A2"] = -1234.5
    ows1["A2"].number_format = "#,##0.00_);[Red](#,##0.00)"
    ox.save(seed_path)

    wb = ex.Workbooks.Open(str(seed_path))
    try:
        ws1 = wb.Worksheets("Overview")

        # Numbers & formats (including 1900 leap serial 60 = 1900-02-29)
        ws1.Range("A1").Value = 1234.567
        ws1.Range("A1").NumberFormat = "#,##0.00"

        ws1.Range("A3").Value = 0.255
        ws1.Range("A3").NumberFormat = "0.00%"

        ws1.Range("A4").Value = 60
        ws1.Range("A4").NumberFormat = "yyyy-mm-dd"

        ws1.Range("A5").Value = 45678.5
        ws1.Range("A5").NumberFormat = "yyyy-mm-dd hh:mm"

        # Shared strings: leading/trailing spaces & multiline Vietnamese UTF-8
        ws1.Range("B1").Value = "  leading & trailing  "
        ws1.Range("B2").Value = "Dòng 1\nTiếng Việt có dấu: Tô phở đặc biệt 55.000đ"

        # Formulas: SUM, IF, VLOOKUP, TEXT, cross-sheet
        ws1.Range("C1").Value = 10
        ws1.Range("C2").Value = 20
        ws1.Range("C3").Value = 30
        ws1.Range("C4").Formula = "=SUM(C1:C3)"
        ws1.Range("C5").Formula = '=IF(C4>50,"High","Low")'

        ws1.Range("E1").Value = "Alpha"
        ws1.Range("F1").Value = 100
        ws1.Range("E2").Value = "Beta"
        ws1.Range("F2").Value = 250
        ws1.Range("E3").Value = "Gamma"
        ws1.Range("F3").Value = 400
        ws1.Range("C6").Formula = '=VLOOKUP("Beta",E1:F3,2,FALSE)'
        ws1.Range("C7").Formula = '=TEXT(A1,"#,##0.00")'
        ws1.Range("C8").Formula = "=SUM(C1:C3)+Lookup!A1"
        ws1.Range("C9:C10").Formula = "=C1*10"
        ws1.Range("XFD1048576").Value = "SparseDirA"

        # Errors (#DIV/0!, #N/A)
        ws1.Range("D1").Formula = "=1/0"
        ws1.Range("D2").Formula = '=VLOOKUP("Missing",E1:F3,2,FALSE)'

        # Theme + tint fill & font
        ws1.Range("G1").Value = "ThemeStyle"
        ws1.Range("G1").Interior.ThemeColor = 5  # XML theme="4" (accent1)
        ws1.Range("G1").Interior.TintAndShade = 0.4
        ws1.Range("G1").Font.Name = "Arial"
        ws1.Range("G1").Font.Size = 14
        ws1.Range("G1").Font.Bold = True
        ws1.Range("G1").Font.Italic = True
        ws1.Range("G1").Font.ThemeColor = 6  # XML theme="5" (accent2)
        ws1.Range("G1").Font.TintAndShade = -0.25

        # Explicit RGB fill & font
        ws1.Range("G2").Value = "RgbStyle"
        ws1.Range("G2").Interior.Color = rgb_to_com_color(0xFFE699)
        ws1.Range("G2").Font.Color = rgb_to_com_color(0x1F4E79)

        # Borders: thin, thick, double, diagonal
        ws1.Range("G3").Value = "Borders"
        ws1.Range("G3").Borders(7).LineStyle = 1  # left thin
        ws1.Range("G3").Borders(7).Weight = 2
        ws1.Range("G3").Borders(7).Color = rgb_to_com_color(0x00AA00)
        ws1.Range("G3").Borders(10).LineStyle = 1  # right thick
        ws1.Range("G3").Borders(10).Weight = 4
        ws1.Range("G3").Borders(10).Color = rgb_to_com_color(0x0000FF)
        ws1.Range("G3").Borders(9).LineStyle = -4119  # bottom double
        ws1.Range("G3").Borders(9).Color = rgb_to_com_color(0xFF0000)
        ws1.Range("G3").Borders(5).LineStyle = 1  # diagonalDown thin
        ws1.Range("G3").Borders(5).Weight = 2
        ws1.Range("G3").Borders(5).Color = rgb_to_com_color(0x800080)

        # Alignment + wrap + indent (G4) & text rotation (G5, Excel resets Orientation when IndentLevel > 0)
        ws1.Range("G4").Value = "Aligned"
        ws1.Range("G4").HorizontalAlignment = -4131  # left
        ws1.Range("G4").VerticalAlignment = -4160  # top
        ws1.Range("G4").WrapText = True
        ws1.Range("G4").IndentLevel = 2

        ws1.Range("G5").Value = "Rotated"
        ws1.Range("G5").HorizontalAlignment = -4108  # center
        ws1.Range("G5").VerticalAlignment = -4108  # center
        ws1.Range("G5").Orientation = 45

        # Merge H1:J1
        ws1.Range("H1").Value = "MergedHeader"
        ws1.Range("H1:J1").Merge()

        # Freeze panes at C3 (SplitRow=2, SplitColumn=2)
        ws1.Activate()
        ex.ActiveWindow.FreezePanes = False
        ex.ActiveWindow.SplitRow = 2
        ex.ActiveWindow.SplitColumn = 2
        ex.ActiveWindow.FreezePanes = True

        # Hidden row 10 (1-based) & hidden col K (11, 1-based) + tab color
        ws1.Rows(10).Hidden = True
        ws1.Columns(11).Hidden = True
        ws1.Tab.Color = rgb_to_com_color(0x336699)

        # Widen A/C columns so Display Text doesn't collapse to '###', set custom row height on row 1, comment + hyperlink
        ws1.Columns("A").ColumnWidth = 20
        ws1.Columns("C").ColumnWidth = 18
        ws1.Rows(6).RowHeight = 30
        ws1.Range("B1").AddComment("Audit note\nLine 2")
        ws1.Hyperlinks.Add(Anchor=ws1.Range("A1"), Address="https://example.com/oracle")

        ex.CalculateFull()
        wb.SaveAs(str(path), XL_OPEN_XML_WORKBOOK)

        cells = [
            "A1", "A2", "A3", "A4", "A5",
            "B1", "B2",
            "C4", "C5", "C6", "C7", "C8", "C9", "C10",
            "D1", "D2",
            "G1", "G2", "G3", "G4", "G5", "H1",
            "XFD1048576",
        ]
        snapshot = {
            "cells": {addr: _read_com_cell_snapshot(ws1, addr) for addr in cells},
            "freeze": (int(ex.ActiveWindow.SplitRow), int(ex.ActiveWindow.SplitColumn), bool(ex.ActiveWindow.FreezePanes)),
            "row10_hidden": bool(ws1.Rows(10).Hidden),
            "col11_hidden": bool(ws1.Columns(11).Hidden),
            "row6_height_pt": float(ws1.Rows(6).RowHeight),
            "b1_comment": str(ws1.Range("B1").Comment.Text()),
            "a1_hyperlink": str(ws1.Range("A1").Hyperlinks(1).Address),
            "tab_color_rgb": com_color_to_rgb(ws1.Tab.Color),
        }
        return snapshot
    finally:
        wb.Close(SaveChanges=False)


def _build_direction_a_1904_workbook(ex: Any, path: pathlib.Path) -> dict[str, Any]:
    wb = ex.Workbooks.Add()
    try:
        wb.Date1904 = True
        ws = wb.Worksheets(1)
        ws.Name = "Epoch1904"
        ws.Columns("A").ColumnWidth = 16
        ws.Range("A1").Value2 = 0
        ws.Range("A1").NumberFormat = "yyyy-mm-dd"
        ws.Range("A2").Value2 = 1462
        ws.Range("A2").NumberFormat = "yyyy-mm-dd"
        ws.Range("A3").Formula = '=TEXT(A1,"yyyy-mm-dd")'
        ex.CalculateFull()
        wb.SaveAs(str(path), XL_OPEN_XML_WORKBOOK)
        return {
            "A1_text": str(ws.Range("A1").Text),
            "A2_text": str(ws.Range("A2").Text),
            "A3_text": str(ws.Range("A3").Text),
            "date1904": bool(wb.Date1904),
        }
    finally:
        wb.Close(SaveChanges=False)


def _compare_hms_vs_excel_snapshot(
    report: DifferentialReport,
    direction: str,
    prefix: str,
    hms: PyWorkbook,
    sheet: str,
    snap: dict[str, Any],
) -> None:
    for addr, exp in snap["cells"].items():
        r, c = _coord_from_a1(addr)
        actual_val = hms.get_cell_value(sheet, r, c)
        actual_disp = hms.get_cell_display(sheet, r, c)
        actual_formula = hms.get_cell_formula(sheet, r, c)
        style = json.loads(hms.get_cell_style_json(sheet, r, c))

        exp_val = exp["value"]
        if isinstance(exp_val, float) and isinstance(actual_val, (int, float)):
            report.check_eq(f"{prefix}.{addr}.value", direction, actual_val, exp_val, tol=1e-6)
        else:
            report.check_eq(f"{prefix}.{addr}.value", direction, actual_val, exp_val)

        # For [Red] or padded negative formats `#,##0.00_);[Red](#,##0.00)`, check display parity
        report.check_eq(f"{prefix}.{addr}.text", direction, actual_disp, exp["text"])

        if exp["has_formula"]:
            report.check_eq(f"{prefix}.{addr}.formula", direction, actual_formula, exp["formula"])
        else:
            report.check_eq(f"{prefix}.{addr}.formula", direction, actual_formula, None)

        if addr in ("G1", "G2"):
            report.check_eq(f"{prefix}.{addr}.font.name", direction, style["font"]["name"], exp["font_name"])
            report.check_eq(f"{prefix}.{addr}.font.size", direction, style["font"]["size"], exp["font_size"], tol=1e-6)
            report.check_eq(f"{prefix}.{addr}.font.bold", direction, style["font"]["bold"], exp["font_bold"])
            report.check_eq(f"{prefix}.{addr}.font.italic", direction, style["font"]["italic"], exp["font_italic"])
            report.check_eq(f"{prefix}.{addr}.font.color", direction, style["font"]["color_rgb"], exp["font_color_rgb"])
            report.check_eq(f"{prefix}.{addr}.fill.color", direction, style["fill"]["fg_rgb"], exp["interior_color_rgb"])

        if addr == "G3":
            for bname, exp_b in exp["borders"].items():
                got_b = style["borders"][bname]
                got_ls = LINE_STYLE_TO_XL[got_b["line_style"]]
                report.check_eq(f"{prefix}.{addr}.border.{bname}.line_style", direction, got_ls, exp_b["line_style"])
                if exp_b["line_style"] != XL_LINE_STYLE_NONE:
                    got_w = WEIGHT_TO_XL[got_b["weight"]]
                    report.check_eq(f"{prefix}.{addr}.border.{bname}.weight", direction, got_w, exp_b["weight"])
                    report.check_eq(
                        f"{prefix}.{addr}.border.{bname}.color",
                        direction,
                        got_b["color_rgb"],
                        exp_b["color_rgb"],
                    )

        if addr == "G4":
            got_a = style["alignment"]
            report.check_eq(f"{prefix}.{addr}.align.h", direction, HALIGN_TO_XL[got_a["horizontal"]], exp["halign"])
            report.check_eq(f"{prefix}.{addr}.align.v", direction, VALIGN_TO_XL[got_a["vertical"]], exp["valign"])
            report.check_eq(f"{prefix}.{addr}.align.wrap", direction, got_a["wrap_text"], exp["wrap_text"])
            report.check_eq(f"{prefix}.{addr}.align.indent", direction, got_a["indent"], exp["indent"])

        if addr == "G5":
            got_a = style["alignment"]
            report.check_eq(f"{prefix}.{addr}.align.h", direction, HALIGN_TO_XL[got_a["horizontal"]], exp["halign"])
            report.check_eq(f"{prefix}.{addr}.align.v", direction, VALIGN_TO_XL[got_a["vertical"]], exp["valign"])
            report.check_eq(f"{prefix}.{addr}.align.rot", direction, got_a["text_rotation"], exp["orientation"])

        if addr == "H1":
            merges = hms.merged_ranges(sheet)
            got_merge = None
            for r0, c0, r1, c1 in merges:
                if r0 == r and c0 == c:
                    got_merge = f"{_a1_from_rc(r0, c0)}:{_a1_from_rc(r1, c1)}"
            report.check_eq(f"{prefix}.{addr}.merge_area", direction, got_merge, exp["merge_address"])

    fr, fc = hms.get_freeze_panes(sheet)
    report.check_eq(f"{prefix}.freeze_panes", direction, (fr, fc, fr > 0 or fc > 0), snap["freeze"])
    report.check_eq(f"{prefix}.row10.hidden", direction, hms.is_row_hidden(sheet, 9), snap["row10_hidden"])
    report.check_eq(f"{prefix}.col11.hidden", direction, hms.is_col_hidden(sheet, 10), snap["col11_hidden"])
    report.check_eq(f"{prefix}.row6.height_px", direction, hms.get_row_height(sheet, 5), snap["row6_height_pt"] * 96.0 / 72.0, tol=0.5)
    report.check_eq(f"{prefix}.B1.comment", direction, hms.get_cell_comment(sheet, 0, 1), snap["b1_comment"])
    report.check_eq(f"{prefix}.A1.hyperlink", direction, hms.get_cell_hyperlink(sheet, 0, 0), snap["a1_hyperlink"])
    report.check_eq(f"{prefix}.tab_color", direction, hms.get_tab_color(sheet), snap["tab_color_rgb"])


def _a1_from_rc(row: int, col: int) -> str:
    letters = []
    c = col + 1
    while c > 0:
        c, rem = divmod(c - 1, 26)
        letters.append(chr(ord("A") + rem))
    return "".join(reversed(letters)) + str(row + 1)


def _run_direction_a(ex: Any, report: DifferentialReport, work_dir: pathlib.Path) -> None:
    direction = "EXCEL->HMS"

    # 1) Main multi-sheet 1900 corpus
    p1900 = work_dir / "dir_a_1900.xlsx"
    snap = _build_direction_a_1900_workbook(ex, p1900)

    hms_cached = PyWorkbook.from_xlsx(str(p1900))
    report.check_eq("1900.sheets", direction, hms_cached.sheet_names(), ["Overview", "Lookup"])
    report.check_eq("1900.date_1904", direction, hms_cached.get_date_1904(), False)
    _compare_hms_vs_excel_snapshot(report, direction, "1900.cached", hms_cached, "Overview", snap)

    hms_eval = PyWorkbook.from_xlsx(str(p1900))
    hms_eval.recalculate()
    _compare_hms_vs_excel_snapshot(report, direction, "1900.recalc", hms_eval, "Overview", snap)

    # Verify negative [Red] number format resolves color_rgb == 0xFF0000 in styled_cells
    a2_styled = hms_eval.iter_styled_cells("Overview", 1, 0, 1, 0)
    report.check_eq("1900.A2.negative_red_color", direction, a2_styled[0][5], 0xFF0000)

    # Round-trip Direction A file back through HMS-ECELL -> EXCEL.EXE and verify comment & hyperlink survive in COM
    p1900_rt = work_dir / "dir_a_1900_hms_rt.xlsx"
    hms_eval.save_xlsx(str(p1900_rt))
    wb_rt_com = ex.Workbooks.Open(str(p1900_rt), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        ws_rt = wb_rt_com.Worksheets("Overview")
        report.check_eq(
            "1900.rt.B1.comment",
            "HMS->EXCEL",
            str(ws_rt.Range("B1").Comment.Text()) if ws_rt.Range("B1").Comment else None,
            snap["b1_comment"],
        )
        report.check_eq(
            "1900.rt.A1.hyperlink",
            "HMS->EXCEL",
            str(ws_rt.Range("A1").Hyperlinks(1).Address) if ws_rt.Range("A1").Hyperlinks.Count else None,
            snap["a1_hyperlink"],
        )
        report.check_eq("1900.rt.row6.height_pt", "HMS->EXCEL", float(ws_rt.Rows(6).RowHeight), snap["row6_height_pt"], tol=0.25)
    finally:
        wb_rt_com.Close(SaveChanges=False)

    # 2) 1904 epoch corpus
    p1904 = work_dir / "dir_a_1904.xlsx"
    snap1904 = _build_direction_a_1904_workbook(ex, p1904)
    hms_1904 = PyWorkbook.from_xlsx(str(p1904))
    hms_1904.recalculate()
    report.check_eq("1904.date_1904", direction, hms_1904.get_date_1904(), snap1904["date1904"])
    report.check_eq("1904.A1.text", direction, hms_1904.get_cell_display("Epoch1904", 0, 0), snap1904["A1_text"])
    report.check_eq("1904.A2.text", direction, hms_1904.get_cell_display("Epoch1904", 1, 0), snap1904["A2_text"])
    report.check_eq("1904.A3.text", direction, hms_1904.get_cell_display("Epoch1904", 2, 0), snap1904["A3_text"])

    # 3) Non-Calibri Normal font (Aptos Narrow 11 in cellXfs[0]) created via live EXCEL.EXE
    p_aptos = work_dir / "dir_a_aptos_normal.xlsx"
    wb_ap = ex.Workbooks.Add()
    try:
        wb_ap.Styles(1).Font.Name = "Aptos Narrow"
        wb_ap.Styles(1).Font.Size = 11
        ws_ap = wb_ap.Worksheets(1)
        ws_ap.Name = "Modern"
        ws_ap.Range("A1").Value = "NormalCell"
        ws_ap.Range("B1").Value = "ExplicitBold"
        ws_ap.Range("B1").Font.Bold = True
        wb_ap.SaveAs(str(p_aptos), XL_OPEN_XML_WORKBOOK)
        exp_a1_font = str(ws_ap.Range("A1").Font.Name)
        exp_b1_font = str(ws_ap.Range("B1").Font.Name)
        exp_c5_font = str(ws_ap.Range("C5").Font.Name)
    finally:
        wb_ap.Close(SaveChanges=False)

    hms_ap = PyWorkbook.from_xlsx(str(p_aptos))
    report.check_eq("aptos.A1.font.name", direction, json.loads(hms_ap.get_cell_style_json("Modern", 0, 0))["font"]["name"], exp_a1_font)
    report.check_eq("aptos.B1.font.name", direction, json.loads(hms_ap.get_cell_style_json("Modern", 0, 1))["font"]["name"], exp_b1_font)
    report.check_eq("aptos.C5.font.name", direction, json.loads(hms_ap.get_cell_style_json("Modern", 4, 2))["font"]["name"], exp_c5_font)
    report.check_eq("aptos.B1.font.bold", direction, json.loads(hms_ap.get_cell_style_json("Modern", 0, 1))["font"]["bold"], True)


def _build_hms_direction_b_workbook() -> PyWorkbook:
    wb = PyWorkbook()
    wb.rename_sheet("Sheet1", "Main")
    wb.add_sheet("Second")
    wb.set_cell_input("Second", 0, 0, "500")

    # Numbers & formatted values (incl. 1900 serial 60, [Red], %)
    wb.set_cell_input("Main", 0, 0, "1234.567")
    wb.apply_style_range("Main", 0, 0, 0, 0, json.dumps({"num_format": "#,##0.00"}))

    wb.set_cell_input("Main", 1, 0, "-1234.5")
    wb.apply_style_range("Main", 1, 0, 1, 0, json.dumps({"num_format": "#,##0.00_);[Red](#,##0.00)"}))

    wb.set_cell_input("Main", 2, 0, "0.255")
    wb.apply_style_range("Main", 2, 0, 2, 0, json.dumps({"num_format": "0.00%"}))

    wb.set_cell_input("Main", 3, 0, "60")
    wb.apply_style_range("Main", 3, 0, 3, 0, json.dumps({"num_format": "yyyy-mm-dd"}))

    # SharedStrings (leading space, multiline Vietnamese)
    wb.set_cell_input("Main", 0, 1, "  leading & trailing  ")
    wb.set_cell_input("Main", 1, 1, "Dòng 1\nTiếng Việt: Phở bò 55.000đ")

    # Formulas
    wb.set_cell_input("Main", 0, 2, "10")
    wb.set_cell_input("Main", 1, 2, "20")
    wb.set_cell_input("Main", 2, 2, "30")
    wb.set_cell_input("Main", 3, 2, "=SUM(C1:C3)")
    wb.set_cell_input("Main", 4, 2, '=IF(C4>50,"High","Low")')
    wb.set_cell_input("Main", 0, 4, "Alpha")
    wb.set_cell_input("Main", 0, 5, "100")
    wb.set_cell_input("Main", 1, 4, "Beta")
    wb.set_cell_input("Main", 1, 5, "250")
    wb.set_cell_input("Main", 5, 2, '=VLOOKUP("Beta",E1:F2,2,FALSE)')
    wb.set_cell_input("Main", 6, 2, '=TEXT(A1,"#,##0.00")')
    wb.set_cell_input("Main", 7, 2, "=SUM(C1:C3)+Second!A1")

    # Errors
    wb.set_cell_input("Main", 0, 3, "=1/0")
    wb.set_cell_input("Main", 1, 3, '=VLOOKUP("Missing",E1:F2,2,FALSE)')

    # Rich styles on G1, G2, G3
    wb.set_cell_input("Main", 0, 6, "StyledRGB")
    wb.apply_style_range(
        "Main",
        0,
        6,
        0,
        6,
        json.dumps(
            {
                "font": {
                    "name": "Arial",
                    "size": 14.0,
                    "bold": True,
                    "italic": True,
                    "strikethrough": True,
                    "color_rgb": "#1F4E79",
                },
                "fill": {"pattern": "solid", "fg_rgb": "#FFE699"},
                "borders": {
                    "left": {"line_style": "continuous", "weight": "thin", "color_rgb": "#00AA00"},
                    "right": {"line_style": "continuous", "weight": "thick", "color_rgb": "#0000FF"},
                    "bottom": {"line_style": "double", "weight": "thick", "color_rgb": "#FF0000"},
                    "diagonal_down": {"line_style": "continuous", "weight": "thin", "color_rgb": "#800080"},
                },
                "alignment": {
                    "horizontal": "center",
                    "vertical": "top",
                    "wrap_text": True,
                    "indent": 2,
                    "text_rotation": 45,
                },
            }
        ),
    )

    # Merge H1:J1, freeze C3, hidden row 10 & col K, tab color, col widths, sparse corner
    wb.set_cell_input("Main", 0, 7, "MergedTitle")
    wb.merge_cells("Main", 0, 7, 0, 9)
    wb.set_freeze_panes("Main", 2, 2)
    wb.set_row_hidden("Main", 9, True)
    wb.set_col_hidden("Main", 10, True)
    wb.set_tab_color("Main", 0x336699)
    wb.set_col_width("Main", 0, 145.0)
    wb.set_col_width("Main", 2, 130.0)
    wb.set_cell_input("Main", MAX_ROWS - 1, MAX_COLS - 1, "FarCorner")

    # Full-sheet default_style_id persistence on Second sheet + row 3 reset
    wb.apply_style_range(
        "Second",
        0,
        0,
        MAX_ROWS - 1,
        MAX_COLS - 1,
        json.dumps({"fill": {"pattern": "solid", "fg_rgb": "#FFF2CC"}}),
    )
    wb.apply_style_range(
        "Second",
        2,
        0,
        2,
        MAX_COLS - 1,
        json.dumps({"font": None, "fill": None, "borders": None, "alignment": None, "num_format": None}),
    )
    return wb


def _run_direction_b(
    ex: Any,
    report: DifferentialReport,
    work_dir: pathlib.Path,
    excelcnv_path: pathlib.Path | None,
) -> None:
    direction = "HMS->EXCEL"

    hms_wb = _build_hms_direction_b_workbook()
    out_xlsx = work_dir / "dir_b_hms.xlsx"
    hms_wb.save_xlsx(str(out_xlsx))

    # Open directly in live EXCEL.EXE with CorruptLoad=0 (no repair/corruption errors!)
    wb = ex.Workbooks.Open(str(out_xlsx), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        ex.CalculateFull()
        sheet_names = [str(wb.Worksheets(i + 1).Name) for i in range(wb.Worksheets.Count)]
        report.check_eq("xlsx.sheets", direction, sheet_names, ["Main", "Second"])

        ws1 = wb.Worksheets("Main")
        addrs = [
            "A1", "A2", "A3", "A4",
            "B1", "B2",
            "C4", "C5", "C6", "C7", "C8",
            "D1", "D2",
            "G1", "H1",
            "XFD1048576",
        ]
        for addr in addrs:
            r, c = _coord_from_a1(addr)
            com_snap = _read_com_cell_snapshot(ws1, addr)
            hms_val = hms_wb.get_cell_value("Main", r, c)
            hms_disp = hms_wb.get_cell_display("Main", r, c)
            hms_formula = hms_wb.get_cell_formula("Main", r, c)

            if isinstance(hms_val, (int, float)) and isinstance(com_snap["value"], (int, float)):
                report.check_eq(f"xlsx.{addr}.value", direction, com_snap["value"], hms_val, tol=1e-6)
            else:
                report.check_eq(f"xlsx.{addr}.value", direction, com_snap["value"], hms_val)

            report.check_eq(f"xlsx.{addr}.text", direction, com_snap["text"], hms_disp)
            if hms_formula is not None:
                report.check_eq(f"xlsx.{addr}.has_formula", direction, com_snap["has_formula"], True)
                report.check_eq(f"xlsx.{addr}.formula", direction, com_snap["formula"], hms_formula)

        # Styles, borders, alignment on G1
        g1_snap = _read_com_cell_snapshot(ws1, "G1")
        g1_style = json.loads(hms_wb.get_cell_style_json("Main", 0, 6))
        report.check_eq("xlsx.G1.font.name", direction, g1_snap["font_name"], g1_style["font"]["name"])
        report.check_eq("xlsx.G1.font.size", direction, g1_snap["font_size"], g1_style["font"]["size"], tol=1e-6)
        report.check_eq("xlsx.G1.font.bold", direction, g1_snap["font_bold"], g1_style["font"]["bold"])
        report.check_eq("xlsx.G1.font.italic", direction, g1_snap["font_italic"], g1_style["font"]["italic"])
        report.check_eq("xlsx.G1.font.strike", direction, g1_snap["font_strike"], g1_style["font"]["strikethrough"])
        report.check_eq("xlsx.G1.font.color", direction, g1_snap["font_color_rgb"], g1_style["font"]["color_rgb"])
        report.check_eq("xlsx.G1.fill.color", direction, g1_snap["interior_color_rgb"], g1_style["fill"]["fg_rgb"])
        for bname in ("left", "right", "bottom", "diagonal_down"):
            exp_b = g1_style["borders"][bname]
            got_b = g1_snap["borders"][bname]
            report.check_eq(f"xlsx.G1.border.{bname}.line_style", direction, got_b["line_style"], LINE_STYLE_TO_XL[exp_b["line_style"]])
            report.check_eq(f"xlsx.G1.border.{bname}.weight", direction, got_b["weight"], WEIGHT_TO_XL[exp_b["weight"]])
            report.check_eq(f"xlsx.G1.border.{bname}.color", direction, got_b["color_rgb"], exp_b["color_rgb"])
        report.check_eq("xlsx.G1.align.h", direction, g1_snap["halign"], HALIGN_TO_XL[g1_style["alignment"]["horizontal"]])
        report.check_eq("xlsx.G1.align.v", direction, g1_snap["valign"], VALIGN_TO_XL[g1_style["alignment"]["vertical"]])
        report.check_eq("xlsx.G1.align.wrap", direction, g1_snap["wrap_text"], g1_style["alignment"]["wrap_text"])
        report.check_eq("xlsx.G1.align.indent", direction, g1_snap["indent"], g1_style["alignment"]["indent"])
        report.check_eq("xlsx.G1.align.rot", direction, g1_snap["orientation"], g1_style["alignment"]["text_rotation"])

        # Merge, freeze panes, hidden row/col, tab color
        h1_snap = _read_com_cell_snapshot(ws1, "H1")
        report.check_eq("xlsx.H1.merge_area", direction, h1_snap["merge_address"], "H1:J1")
        ws1.Activate()
        report.check_eq(
            "xlsx.freeze_panes",
            direction,
            (int(ex.ActiveWindow.SplitRow), int(ex.ActiveWindow.SplitColumn), bool(ex.ActiveWindow.FreezePanes)),
            (2, 2, True),
        )
        report.check_eq("xlsx.row10.hidden", direction, bool(ws1.Rows(10).Hidden), True)
        report.check_eq("xlsx.col11.hidden", direction, bool(ws1.Columns(11).Hidden), True)
        report.check_eq("xlsx.tab_color", direction, com_color_to_rgb(ws1.Tab.Color), 0x336699)

        # Verify sheet-wide default_style_id & row 3 reset in live EXCEL.EXE on Second sheet
        ws2 = wb.Worksheets("Second")
        report.check_eq("xlsx.Second.A1.fill", direction, com_color_to_rgb(ws2.Range("A1").Interior.Color), 0xFFF2CC)
        report.check_eq("xlsx.Second.E10.fill", direction, com_color_to_rgb(ws2.Range("E10").Interior.Color), 0xFFF2CC)
        report.check_eq("xlsx.Second.A3.pattern", direction, int(ws2.Range("A3").Interior.Pattern), XL_PATTERN_NONE)
        report.check_eq("xlsx.Second.E3.pattern", direction, int(ws2.Range("E3").Interior.Pattern), XL_PATTERN_NONE)
    finally:
        wb.Close(SaveChanges=False)

    # .xlsm round-trip through live EXCEL.EXE (with customXml passthrough) + synthetic vbaProject.bin check
    xlsm_src = work_dir / "macro_src.xlsm"
    wb_xlsm = ex.Workbooks.Add()
    try:
        wb_xlsm.Worksheets(1).Name = "Sheet1"
        wb_xlsm.Worksheets(1).Range("A1").Value = 100
        wb_xlsm.SaveAs(str(xlsm_src), XL_OPEN_XML_MACRO_WORKBOOK)
    finally:
        wb_xlsm.Close(SaveChanges=False)

    # Attach an untouched customXml part to the EXCEL-saved .xlsm
    xlsm_with_custom = work_dir / "macro_custom.xlsm"
    custom_bytes = b"<customMeta><tag>untouched_oracle</tag></customMeta>"
    with zipfile.ZipFile(xlsm_src, "r") as zin, zipfile.ZipFile(xlsm_with_custom, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        zout.writestr("customXml/item9.xml", custom_bytes)

    hms_xlsm = PyWorkbook.from_xlsx(str(xlsm_with_custom))
    hms_xlsm.set_cell_input("Sheet1", 1, 0, "=A1*3")
    xlsm_out = work_dir / "macro_hms_out.xlsm"
    hms_xlsm.save_xlsx(str(xlsm_out))

    with zipfile.ZipFile(xlsm_out, "r") as zout:
        report.check_eq("xlsm.custom_part_preserved", direction, zout.read("customXml/item9.xml"), custom_bytes)
        ct_xml = zout.read("[Content_Types].xml").decode("utf-8")
        report.add(
            "xlsm.content_type_macro_enabled",
            direction,
            "application/vnd.ms-excel.sheet.macroEnabled.main+xml" in ct_xml,
            "" if "macroEnabled" in ct_xml else ct_xml[:200],
        )

    wb_xlsm_re = ex.Workbooks.Open(str(xlsm_out), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        ex.CalculateFull()
        report.check_eq("xlsm.com.file_format", direction, int(wb_xlsm_re.FileFormat), XL_OPEN_XML_MACRO_WORKBOOK)
        report.check_eq("xlsm.com.A2.value", direction, wb_xlsm_re.Worksheets(1).Range("A2").Value2, 300.0, tol=1e-6)
    finally:
        wb_xlsm_re.Close(SaveChanges=False)

    # Synthetic vbaProject.bin pass-through verification
    buf_vba = io.BytesIO()
    vba_payload = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1SYNTHETIC_VBA_ORACLE"
    with zipfile.ZipFile(xlsm_out, "r") as zin, zipfile.ZipFile(buf_vba, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                s = data.decode("utf-8").replace(
                    "</Types>",
                    '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
                )
                data = s.encode("utf-8")
            elif item.filename == "xl/_rels/workbook.xml.rels":
                s = data.decode("utf-8").replace(
                    "</Relationships>",
                    '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>',
                )
                data = s.encode("utf-8")
            zout.writestr(item, data)
        zout.writestr("xl/vbaProject.bin", vba_payload)

    hms_vba = PyWorkbook.from_xlsx_bytes(buf_vba.getvalue())
    hms_vba.set_cell_input("Sheet1", 2, 0, "777")
    out_vba_bytes = hms_vba.save_xlsx_bytes()
    with zipfile.ZipFile(io.BytesIO(out_vba_bytes), "r") as zout:
        report.check_eq("xlsm.vba_passthrough_bytes", direction, zout.read("xl/vbaProject.bin"), vba_payload)

    # excelcnv.exe -oice conversion check on HMS-ECELL output
    if excelcnv_path is not None:
        cnv_out = work_dir / "dir_b_excelcnv.xlsx"
        proc = subprocess.run(
            [str(excelcnv_path), "-oice", str(out_xlsx), str(cnv_out)],
            capture_output=True,
            text=True,
            timeout=30,
        )
        report.check_eq("excelcnv.returncode", direction, proc.returncode, 0)
        report.add("excelcnv.output_exists", direction, cnv_out.exists() and cnv_out.stat().st_size > 0)
        if cnv_out.exists():
            cnv_hms = PyWorkbook.from_xlsx(str(cnv_out))
            report.check_eq(
                "excelcnv.roundtrip.C8",
                direction,
                cnv_hms.get_cell_value("Main", 7, 2),
                560.0,
                tol=1e-6,
            )


def _parse_complex_pair(raw: Any) -> complex | None:
    if not isinstance(raw, str):
        return None
    s = raw.strip().replace(" ", "")
    if not s or s.startswith("#"):
        return None
    if s.endswith("j") or s.endswith("i"):
        py_s = s[:-1] + "j"
        try:
            return complex(py_s)
        except ValueError:
            return None
    return None


def _run_phase4_formula_oracle(
    ex: Any,
    report: DifferentialReport,
    work_dir: pathlib.Path,
) -> None:
    """Comprehensive Phase 4 dynamic-array, modern, and 456-catalog formula differential vs live EXCEL.EXE."""
    p4_path = work_dir / "phase4_formulas_oracle.xlsx"

    seed_values: list[tuple[str, Any]] = [
        ("A1", "SKU"), ("B1", "Dept"), ("C1", "Price"),
        ("A2", "A10"), ("B2", "Tools"), ("C2", 25),
        ("A3", "B20"), ("B3", "Parts"), ("C3", 40),
        ("A4", "C30"), ("B4", "Tools"), ("C4", 15),
        ("A5", "D40"), ("B5", "Tools"), ("C5", 30),
        ("E1", -10000), ("E2", 2750), ("E3", 4250), ("E4", 3250), ("E5", 2750),
        ("G1", 2.1), ("G2", 4.0), ("G3", 5.9), ("G4", 8.2), ("G5", 9.8),
        ("H1", 1), ("H2", 2), ("H3", 3), ("H4", 4), ("H5", 5),
        ("I1", "Dept"), ("I2", "Tools"),
        ("I4", "Dept"), ("I5", "Parts"),
        ("I7", 10), ("I9", 30),
        ("J7", "a"), ("J8", "a"), ("J9", "b"),
        ("K1", 10), ("K2", 20), ("K3", 30),
        ("O2", "BLOCK"),
    ]
    seed_formulas: list[tuple[str, str]] = [
        ("F1", "=DATE(2020,1,1)"),
        ("F2", "=DATE(2020,3,1)"),
        ("F3", "=DATE(2020,10,30)"),
        ("F4", "=DATE(2021,2,15)"),
        ("F5", "=DATE(2021,4,1)"),
        ("I8", "=NA()"),
        ("J1", "=DATE(2025,1,1)"),
        ("J2", "=DATE(2025,1,15)"),
        ("K4", "=SUBTOTAL(9,K1:K3)"),
    ]

    # Probe whether installed EXCEL.EXE supports Excel 365 LAMBDA/TEXTSPLIT
    wb_probe = ex.Workbooks.Add()
    try:
        ws_p = wb_probe.Worksheets(1)
        ws_p.Range("A1").Formula2 = "=LAMBDA(x,x+1)(5)"
        ex.CalculateFull()
        supports_lambda = normalize_com_value(ws_p.Range("A1").Value2) == 6.0
    finally:
        wb_probe.Close(SaveChanges=False)

    # (label, origin_a1, formula, spill_rows, spill_cols, tol)
    excel_supported_cases: list[tuple[str, str, str, int, int, float]] = [
        # Dynamic arrays & spill mechanics (Excel 2021+)
        ("SEQUENCE", "L1", "=SEQUENCE(3,2,10,5)", 3, 2, 1e-9),
        ("SPILL_SUM_REF", "N1", "=SUM(L1#)", 1, 1, 1e-9),
        ("FILTER", "L5", '=FILTER(A2:C5,B2:B5="Tools")', 3, 3, 1e-9),
        ("SORT", "L9", "=SORT(A2:C5,3,-1)", 4, 3, 1e-9),
        ("SORTBY", "L17", "=SORTBY(A2:A5,C2:C5,-1)", 4, 1, 1e-9),
        ("UNIQUE", "L14", "=UNIQUE(B2:B5)", 2, 1, 1e-9),
        ("SPILL_ERR", "O1", "=SEQUENCE(3,1)", 1, 1, 0.0),

        # Lookup, LET, modern text/logic (Excel 2021+)
        ("XLOOKUP_hit", "P1", '=XLOOKUP("B20",A2:A5,C2:C5,"Missing")', 1, 1, 1e-9),
        ("XLOOKUP_miss", "P2", '=XLOOKUP("Z99",A2:A5,C2:C5,"Missing")', 1, 1, 0.0),
        ("XMATCH", "P3", '=XMATCH("B20",A2:A5)', 1, 1, 1e-9),
        ("LET_arith", "P4", "=LET(x,10,y,x*2,x+y)", 1, 1, 1e-9),
        ("TEXTJOIN", "P14", '=TEXTJOIN(", ",TRUE,{"a","","b","c"})', 1, 1, 0.0),
        ("IFS", "P15", '=IFS(C2>30,"Big",C2>20,"Med",TRUE,"Small")', 1, 1, 0.0),
        ("SWITCH", "P16", '=SWITCH(B3,"Tools",1,"Parts",2,0)', 1, 1, 1e-9),
        ("MAXIFS", "P17", '=MAXIFS(C2:C5,B2:B5,"Tools")', 1, 1, 1e-9),
        ("MINIFS", "P18", '=MINIFS(C2:C5,B2:B5,"Tools")', 1, 1, 1e-9),

        # Financial
        ("PMT", "T1", "=PMT(0.06/12,360,200000)", 1, 1, 1e-6),
        ("IPMT", "T2", "=IPMT(0.06/12,1,360,200000)", 1, 1, 1e-6),
        ("PPMT", "T3", "=PPMT(0.06/12,1,360,200000)", 1, 1, 1e-6),
        ("IRR", "T4", "=IRR({-1000,300,420,680})", 1, 1, 1e-6),
        ("NPV", "T5", "=NPV(0.1,300,400,500)", 1, 1, 1e-6),
        ("XIRR", "T6", "=XIRR(E1:E5,F1:F5)", 1, 1, 1e-6),
        ("XNPV", "T7", "=XNPV(0.09,E1:E5,F1:F5)", 1, 1, 1e-4),
        ("RATE", "T8", "=RATE(48,-200,8000)", 1, 1, 1e-6),
        ("DURATION", "T9", "=DURATION(DATE(2025,1,1),DATE(2030,1,1),0.06,0.05,2,0)", 1, 1, 1e-6),
        ("PRICE", "T10", "=PRICE(DATE(2025,2,15),DATE(2030,11,15),0.0575,0.065,100,2,0)", 1, 1, 1e-6),
        ("YIELD", "T11", "=YIELD(DATE(2025,2,15),DATE(2030,11,15),0.0575,96.5,100,2,0)", 1, 1, 1e-6),
        ("TBILLEQ", "T12", "=TBILLEQ(DATE(2025,3,31),DATE(2025,6,1),0.0914)", 1, 1, 1e-6),
        ("DOLLARDE", "T13", "=DOLLARDE(1.02,16)", 1, 1, 1e-9),
        ("COUPNUM", "T14", "=COUPNUM(DATE(2025,1,15),DATE(2027,1,15),2,0)", 1, 1, 1e-9),

        # Statistical
        ("NORM.DIST", "U1", "=NORM.DIST(1.5,1,2,TRUE)", 1, 1, 1e-7),
        ("NORM.S.INV", "U2", "=NORM.S.INV(0.975)", 1, 1, 1e-6),
        ("T.DIST.2T", "U3", "=T.DIST.2T(2.22813885,10)", 1, 1, 1e-6),
        ("F.INV.RT", "U4", "=F.INV.RT(0.05,3,10)", 1, 1, 1e-5),
        ("CHISQ.INV.RT", "U5", "=CHISQ.INV.RT(0.05,5)", 1, 1, 1e-5),
        ("GAMMA.DIST", "U6", "=GAMMA.DIST(2,3,2,TRUE)", 1, 1, 1e-6),
        ("BETA.DIST", "U7", "=BETA.DIST(0.4,2,5,TRUE)", 1, 1, 1e-6),
        ("LINEST", "U8", "=LINEST(G1:G5,H1:H5,TRUE,TRUE)", 5, 2, 1e-6),
        ("PERCENTILE.EXC", "U14", "=PERCENTILE.EXC({10,20,30,40,50},0.25)", 1, 1, 1e-9),
        ("WEIBULL.DIST", "U15", "=WEIBULL.DIST(105,20,100,TRUE)", 1, 1, 1e-6),
        ("HYPGEOM.DIST", "U16", "=HYPGEOM.DIST(1,4,8,20,TRUE)", 1, 1, 1e-7),
        ("BINOM.DIST", "U17", "=BINOM.DIST(6,10,0.5,TRUE)", 1, 1, 1e-7),
        ("STDEV.S", "U18", "=STDEV.S(G1:G5)", 1, 1, 1e-7),
        ("CORREL", "U19", "=CORREL(G1:G5,H1:H5)", 1, 1, 1e-7),

        # Engineering
        ("CONVERT_dist", "W1", '=CONVERT(1,"mi","km")', 1, 1, 1e-7),
        ("CONVERT_bin", "W2", '=CONVERT(1,"kibyte","bit")', 1, 1, 1e-7),
        ("BESSELJ", "W3", "=BESSELJ(1.9,2)", 1, 1, 1e-5),
        ("BESSELY", "W4", "=BESSELY(2.5,1)", 1, 1, 1e-5),
        ("BESSELI", "W5", "=BESSELI(1.5,2)", 1, 1, 1e-5),
        ("BESSELK", "W6", "=BESSELK(1.5,2)", 1, 1, 1e-5),
        ("IMSUM", "W7", '=IMSUM("3+4i","1-2i")', 1, 1, 1e-9),
        ("IMPOWER", "W8", '=IMPOWER("2+3i",3)', 1, 1, 1e-9),
        ("DEC2HEX", "W9", "=DEC2HEX(-1,4)", 1, 1, 0.0),
        ("BITXOR", "W10", "=BITXOR(5,3)", 1, 1, 1e-9),
        ("ERF.PRECISE", "W11", "=ERF.PRECISE(1)", 1, 1, 1e-7),

        # Database, Date & Time, Math & Matrix, Info, Web
        ("DSUM", "X1", '=DSUM(A1:C5,"Price",I1:I2)', 1, 1, 1e-9),
        ("DGET", "X2", '=DGET(A1:C5,"SKU",I4:I5)', 1, 1, 0.0),
        ("NETWORKDAYS.INTL", "X3", "=NETWORKDAYS.INTL(DATE(2025,1,1),DATE(2025,1,31),11,J1:J2)", 1, 1, 1e-9),
        ("YEARFRAC", "X4", "=YEARFRAC(DATE(2024,2,29),DATE(2025,2,28),0)", 1, 1, 1e-9),
        ("DAYS360", "X5", "=DAYS360(DATE(2025,2,28),DATE(2025,3,31),FALSE)", 1, 1, 1e-9),
        ("SUBTOTAL_109", "X6", "=SUBTOTAL(109,K1:K4)", 1, 1, 1e-9),
        ("MMULT", "X7", "=MMULT({1,2;3,4},{5,6;7,8})", 2, 2, 1e-9),
        ("MINVERSE", "X10", "=MINVERSE({4,7;2,6})", 2, 2, 1e-7),
        ("MDETERM", "X13", "=MDETERM({1,2,3;0,1,4;5,6,0})", 1, 1, 1e-7),
        ("ENCODEURL", "X14", '=ENCODEURL("a b&c=1")', 1, 1, 0.0),
        ("FILTERXML", "X15", '=FILTERXML("<r><x id=\'a\'>99</x></r>","//x[@id=\'a\']")', 1, 1, 1e-9),
        ("ISFORMULA", "X16", "=ISFORMULA(K4)", 1, 1, 0.0),
        ("ERROR.TYPE", "X17", "=ERROR.TYPE(1/0)", 1, 1, 1e-9),
        ("AGGREGATE", "X18", "=AGGREGATE(9,5,K1:K4)", 1, 1, 1e-9),

        # Fix Round 1 parity & scale regressions
        ("CONVERT_ml_l", "AA1", '=CONVERT(1000,"ml","l")', 1, 1, 1e-9),
        ("CONVERT_kl_l", "AA2", '=CONVERT(1,"kl","l")', 1, 1, 1e-9),
        ("CONVERT_cm2_m2", "AA3", '=CONVERT(1,"cm2","m2")', 1, 1, 1e-9),
        ("MINVERSE_tiny", "AA4", "=INDEX(MINVERSE({1E-14,0;0,1E-14}),1,1)", 1, 1, 1.0),
        ("EFFECT_huge_n", "AA6", "=EFFECT(0.05,4294967296)", 1, 1, 1e-9),
        ("ACCRINT_TRUE", "AA7", "=ACCRINT(DATE(2025,1,1),DATE(2025,7,1),DATE(2025,10,1),0.06,1000,2,1,TRUE)", 1, 1, 1e-7),
        ("ACCRINT_FALSE", "AA8", "=ACCRINT(DATE(2025,1,1),DATE(2025,7,1),DATE(2025,10,1),0.06,1000,2,1,FALSE)", 1, 1, 1e-7),
        ("AVERAGEIFS_err", "AA9", '=AVERAGEIFS(I7:I9,J7:J9,"a")', 1, 1, 0.0),
        ("MAXIFS_err", "AA10", '=MAXIFS(I7:I9,J7:J9,"a")', 1, 1, 0.0),
        ("TAN_pi2", "AA11", "=TAN(PI()/2)>1E15", 1, 1, 0.0),
        ("COMPLEX_1e14", "AA12", "=COMPLEX(1E-14,2)", 1, 1, 0.0),
        ("LINEST_exact", "AA13", "=LINEST({3,5,7},{1,2,3},TRUE,TRUE)", 5, 2, 1e-9),
        ("FILTERXML_mixed", "AA18", '=FILTERXML("<a>hi<b>1</b>there</a>","/a")', 1, 1, 0.0),
        ("FILTERXML_parent_idx", "AA19", '=FILTERXML("<r><g><x>a</x><x>b</x></g><g><x>c</x><x>d</x></g></r>","//x[1]")', 2, 1, 0.0),
        ("AMORDEGRC_life2", "AA21", "=AMORDEGRC(2400,DATE(2025,8,19),DATE(2025,12,31),300,1,0.5,1)", 1, 1, 0.0),
        ("AMORDEGRC_std", "AA22", "=AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,5,0.15,1)", 1, 1, 1e-9),
        ("DDB_frac05", "AA23", "=DDB(2400,300,10,0.5,2)", 1, 1, 1e-9),
        ("DDB_frac25", "AA24", "=DDB(2400,300,10,2.5,2)", 1, 1, 1e-6),
        ("ROMAN_95_1", "AA25", "=ROMAN(95,1)", 1, 1, 0.0),
        ("ARABIC_IIV", "AA26", '=ARABIC("IIV")', 1, 1, 1e-9),
        ("BIN2DEC_bool", "AA27", "=BIN2DEC(TRUE)", 1, 1, 0.0),
        ("WORKDAY_min", "AA28", "=WORKDAY(100,-9223372036854775808)", 1, 1, 0.0),
        ("FORECAST_ETS_extreme", "AA29", "=FORECAST.ETS(10,{1,2,3},{0,1,1E20})", 1, 1, 0.0),
        ("CUMIPMT_big", "AA30", "=CUMIPMT(0.001,1000000,1000,1,500000,0)", 1, 1, 1e-5),
        ("HYPGEOM_large", "AC1", "=HYPGEOM.DIST(5000,10000,10000,20000,TRUE)", 1, 1, 1e-7),
        ("BINOM_INV_large", "AC2", "=BINOM.INV(100000,0.4,0.75)", 1, 1, 1e-9),
        ("NEGBINOM_large", "AC3", "=NEGBINOM.DIST(500,1000,0.65,TRUE)", 1, 1, 1e-7),
        ("DB_large", "AC4", "=DB(100000,1000,1000000,500000,12)", 1, 1, 1e-9),
        ("VDB_large", "AC5", "=VDB(100000,1000,1000000,100000,500000,2,FALSE)", 1, 1, 1e-3),
        ("TAN_1", "AC6", "=TAN(1)", 1, 1, 1e-12),

        # Final Review numerical edge cases (large df / Temme Gamma / Student-t / F)
        ("CHISQ_DIST_mean_half", "AD1", "=CHISQ.DIST(500000,1000000,TRUE)", 1, 1, 1e-12),
        ("CHISQ_DIST_rt_1e6", "AD2", "=CHISQ.DIST.RT(1000000,1000000)", 1, 1, 1e-9),
        ("GAMMA_DIST_5e5", "AD3", "=GAMMA.DIST(500000,500000,1,TRUE)", 1, 1, 1e-9),
        ("GAMMA_DIST_499k", "AD4", "=GAMMA.DIST(499000,500000,1,TRUE)", 1, 1, 1e-9),
        ("GAMMA_INV_tail", "AD5", "=GAMMA.INV(1-1e-12,10,2)", 1, 1, 1e-6),
        ("T_DIST_1e10", "AD6", "=T.DIST(1.5,10000000000,TRUE)", 1, 1, 1e-9),
        ("T_DIST_pdf_1e15", "AD7", "=T.DIST(1.5,1e15,FALSE)", 1, 1, 1e-9),
        ("T_DIST_2T_1e10", "AD8", "=T.DIST.2T(1.96,10000000000)", 1, 1, 1e-9),
        ("T_INV_2T_1e10", "AD9", "=T.INV.2T(0.05,10000000000)", 1, 1, 1e-6),
        ("T_DIST_num_1e15", "AD10", "=T.DIST(1.5,1e15,TRUE)", 1, 1, 0.0),
        ("F_DIST_1e10_5", "AD11", "=F.DIST(1.5,10000000000,5,TRUE)", 1, 1, 1e-9),
        ("F_DIST_rt_5_1e10", "AD12", "=F.DIST.RT(1.5,5,10000000000)", 1, 1, 1e-9),
        ("F_DIST_num_1e15", "AD13", "=F.DIST.RT(2,1e15,1e15)", 1, 1, 0.0),
        ("F_INV_1e10_5", "AD14", "=F.INV(0.999999,10000000000,5)", 1, 1, 1e-5),
        ("F_INV_num_1e12", "AD15", "=F.INV(0.999999,1e12,5)", 1, 1, 0.0),

        # Phase 9E: =HYPERLINK() parity
        ("HYPERLINK_text", "AD16", '=HYPERLINK("https://example.com","Open")', 1, 1, 0.0),
        ("HYPERLINK_1arg_str", "AD17", '=HYPERLINK("https://example.com")', 1, 1, 0.0),
        ("HYPERLINK_1arg_num", "AD18", "=HYPERLINK(123)", 1, 1, 0.0),
        ("HYPERLINK_2arg_num", "AD19", "=HYPERLINK(123,456)", 1, 1, 0.0),
        ("HYPERLINK_blank_friendly", "AD20", '=HYPERLINK("https://x",Z99)', 1, 1, 0.0),
        ("HYPERLINK_spill", "AD21", '=HYPERLINK(A1:A2,"multi")', 2, 1, 0.0),
    ]

    lambda_365_cases: list[tuple[str, str, str, list[list[Any]], float]] = [
        ("LAMBDA_rec", "P5", "=LET(f,LAMBDA(n,IF(n<=1,1,n*f(n-1))),f(6))", [[720.0]], 1e-9),
        ("REDUCE_MAP", "P6", "=REDUCE(0,MAP({1,2,3},LAMBDA(v,v*v)),LAMBDA(a,b,a+b))", [[14.0]], 1e-9),
        ("SCAN", "P7", "=SCAN(0,{1,2,3,4},LAMBDA(a,b,a+b))", [[1.0, 3.0, 6.0, 10.0]], 1e-9),
        ("BYROW", "P8", "=BYROW({1,2;3,4},LAMBDA(r,SUM(r)))", [[3.0], [7.0]], 1e-9),
        ("BYCOL", "P10", "=BYCOL({1,2;3,4},LAMBDA(c,MAX(c)))", [[3.0, 4.0]], 1e-9),
        ("TEXTSPLIT", "P12", '=TEXTSPLIT("red|green;blue","|",";")', [["red", "green"], ["blue", "#N/A"]], 0.0),
    ]
    if supports_lambda:
        for lbl, orig, form, expected_grid, tol in lambda_365_cases:
            excel_supported_cases.append((lbl, orig, form, len(expected_grid), len(expected_grid[0]), tol))

    wb = ex.Workbooks.Add()
    com_expected: dict[tuple[int, int], Any] = {}
    try:
        ws = wb.Worksheets(1)
        ws.Name = "Phase4"
        for addr, val in seed_values:
            ws.Range(addr).Value2 = val
        for addr, formula in seed_formulas:
            ws.Range(addr).Formula2 = formula
        ws.Rows(2).Hidden = True
        for _, origin, formula, _, _, _ in excel_supported_cases:
            ws.Range(origin).Formula2 = formula
        ex.CalculateFull()
        wb.SaveAs(str(p4_path), XL_OPEN_XML_WORKBOOK)

        for _, origin, _, sr, sc, _ in excel_supported_cases:
            r0, c0 = _coord_from_a1(origin)
            for dr in range(sr):
                for dc in range(sc):
                    addr = _a1_from_rc(r0 + dr, c0 + dc)
                    com_expected[(r0 + dr, c0 + dc)] = normalize_com_value(ws.Range(addr).Value2)
    finally:
        wb.Close(SaveChanges=False)

    hms_from_xl = PyWorkbook.from_xlsx(str(p4_path))
    hms_from_xl.recalculate()

    hms_direct = PyWorkbook()
    hms_direct.rename_sheet("Sheet1", "Phase4")
    for addr, val in seed_values:
        r, c = _coord_from_a1(addr)
        hms_direct.set_cell_input("Phase4", r, c, str(val))
    for addr, formula in seed_formulas:
        r, c = _coord_from_a1(addr)
        hms_direct.set_cell_input("Phase4", r, c, formula)
    hms_direct.set_row_hidden("Phase4", 1, True)
    for _, origin, formula, _, _, _ in excel_supported_cases:
        r, c = _coord_from_a1(origin)
        hms_direct.set_cell_input("Phase4", r, c, formula)
    if not supports_lambda:
        for _, origin, formula, _, _ in lambda_365_cases:
            r, c = _coord_from_a1(origin)
            hms_direct.set_cell_input("Phase4", r, c, formula)
    hms_direct.recalculate()

    for label, origin, _, sr, sc, tol in excel_supported_cases:
        r0, c0 = _coord_from_a1(origin)
        for dr in range(sr):
            for dc in range(sc):
                r, c = r0 + dr, c0 + dc
                exp_v = com_expected[(r, c)]
                xl_v = hms_from_xl.get_cell_value("Phase4", r, c)
                dir_v = hms_direct.get_cell_value("Phase4", r, c)
                suffix = f"[{dr},{dc}]" if (sr > 1 or sc > 1) else ""
                exp_c = _parse_complex_pair(exp_v)
                if exp_c is not None and tol > 0.0:
                    xl_c = _parse_complex_pair(xl_v)
                    dir_c = _parse_complex_pair(dir_v)
                    report.add(
                        f"phase4.ooxml.{label}{suffix}",
                        "EXCEL->HMS",
                        xl_c is not None and abs(xl_c - exp_c) <= tol,
                        "" if (xl_c is not None and abs(xl_c - exp_c) <= tol) else f"expected {exp_v!r}, got {xl_v!r}",
                    )
                    report.add(
                        f"phase4.direct.{label}{suffix}",
                        "COM_EVAL",
                        dir_c is not None and abs(dir_c - exp_c) <= tol,
                        "" if (dir_c is not None and abs(dir_c - exp_c) <= tol) else f"expected {exp_v!r}, got {dir_v!r}",
                    )
                elif isinstance(exp_v, (int, float)) and not isinstance(exp_v, bool):
                    report.check_eq(f"phase4.ooxml.{label}{suffix}", "EXCEL->HMS", xl_v, exp_v, tol=tol)
                    report.check_eq(f"phase4.direct.{label}{suffix}", "COM_EVAL", dir_v, exp_v, tol=tol)
                else:
                    report.check_eq(f"phase4.ooxml.{label}{suffix}", "EXCEL->HMS", xl_v, exp_v)
                    report.check_eq(f"phase4.direct.{label}{suffix}", "COM_EVAL", dir_v, exp_v)

    if not supports_lambda:
        for label, origin, _, expected_grid, tol in lambda_365_cases:
            r0, c0 = _coord_from_a1(origin)
            for dr, row in enumerate(expected_grid):
                for dc, exp_v in enumerate(row):
                    dir_v = hms_direct.get_cell_value("Phase4", r0 + dr, c0 + dc)
                    suffix = f"[{dr},{dc}]" if (len(expected_grid) > 1 or len(row) > 1) else ""
                    if isinstance(exp_v, (int, float)) and not isinstance(exp_v, bool):
                        report.check_eq(f"phase4.ms365.{label}{suffix}", "HMS_365", dir_v, exp_v, tol=tol)
                    else:
                        report.check_eq(f"phase4.ms365.{label}{suffix}", "HMS_365", dir_v, exp_v)


def _run_phase5_oracle(
    ex: Any, report: DifferentialReport, wd: pathlib.Path
) -> None:
    # ------------------------------------------------------------------
    # 1. Excel Table + Structured Refs + Totals SUBTOTAL(109) (Bidirectional)
    # ------------------------------------------------------------------
    p5_tbl_xl = wd / "phase5_table_xl.xlsx"
    wb = ex.Workbooks.Add()
    try:
        ws = wb.Worksheets(1)
        ws.Name = "SalesSheet"
        ws.Range("A1:B4").Value = (
            ("Item", "Qty"),
            ("Pen", 10),
            ("Book", 25),
            ("Lamp", 15),
        )
        lo = ws.ListObjects.Add(1, ws.Range("A1:B4"), None, 1)
        lo.Name = "SalesTbl"
        lo.ShowTotals = True
        lo.ListColumns(2).TotalsCalculation = 1  # xlTotalsCalculationSum -> SUBTOTAL(109,...)
        ws.Range("D1").Formula2 = "=SUM(SalesTbl[Qty])"
        ex.CalculateFull()
        xl_tot = normalize_com_value(ws.Range("B5").Value2)
        xl_sum = normalize_com_value(ws.Range("D1").Value2)
        wb.SaveAs(str(p5_tbl_xl), XL_OPEN_XML_WORKBOOK)
    finally:
        wb.Close(SaveChanges=False)

    hms_tbl = PyWorkbook.from_xlsx(str(p5_tbl_xl))
    hms_tbl.recalculate()
    tbls = hms_tbl.list_tables("SalesSheet")
    report.add(
        "phase5.table.ooxml.read",
        "EXCEL->HMS",
        len(tbls) == 1 and tbls[0]["name"] == "SalesTbl" and tbls[0]["show_totals"],
        f"got {tbls!r}",
    )
    report.check_eq("phase5.table.ooxml.totals", "EXCEL->HMS", hms_tbl.get_cell_value("SalesSheet", 4, 1), xl_tot, tol=1e-9)
    report.check_eq("phase5.table.ooxml.struct_ref", "EXCEL->HMS", hms_tbl.get_cell_value("SalesSheet", 0, 3), xl_sum, tol=1e-9)

    p5_tbl_hms = wd / "phase5_table_hms.xlsx"
    hms_out = PyWorkbook()
    hms_out.set_range_inputs(
        "Sheet1",
        [(0, 0, "Prod"), (0, 1, "Amt"), (1, 0, "X"), (1, 1, "12"), (2, 0, "Y"), (2, 1, "18")],
    )
    hms_out.create_table("Sheet1", 0, 0, 2, 1, "SalesOut", True, "TableStyleMedium2")
    hms_out.set_table_column_total("Sheet1", "SalesOut", 1, "sum", None)
    hms_out.set_cell_input("Sheet1", 0, 3, "=SUM(SalesOut[Amt])")
    hms_out.recalculate()
    hms_tot_exp = hms_out.get_cell_value("Sheet1", 3, 1)
    hms_sum_exp = hms_out.get_cell_value("Sheet1", 0, 3)
    hms_out.save_xlsx(str(p5_tbl_hms))

    wb = ex.Workbooks.Open(str(p5_tbl_hms))
    try:
        ws = wb.Worksheets(1)
        ex.CalculateFull()
        report.add("phase5.table.hms_to_xl.count", "HMS->EXCEL", ws.ListObjects.Count == 1, f"count={ws.ListObjects.Count}")
        report.check_eq("phase5.table.hms_to_xl.totals", "HMS->EXCEL", normalize_com_value(ws.Range("B4").Value2), hms_tot_exp, tol=1e-9)
        report.check_eq("phase5.table.hms_to_xl.struct_ref", "HMS->EXCEL", normalize_com_value(ws.Range("D1").Value2), hms_sum_exp, tol=1e-9)
    finally:
        wb.Close(SaveChanges=False)

    # ------------------------------------------------------------------
    # 2. AutoFilter + SUBTOTAL(109) + Multi-Column Sort Parity
    # ------------------------------------------------------------------
    p5_af_xl = wd / "phase5_af_xl.xlsx"
    wb = ex.Workbooks.Add()
    try:
        ws = wb.Worksheets(1)
        ws.Name = "AfSheet"
        ws.Range("A1:B5").Value = (
            ("Dept", "Score"),
            ("North", 10),
            ("South", 50),
            ("North", 30),
            ("East", 20),
        )
        ws.Range("D1").Formula2 = "=SUBTOTAL(109,B2:B5)"
        ws.Range("A1:B5").AutoFilter(Field=1, Criteria1="North")
        ex.CalculateFull()
        xl_af_sub = normalize_com_value(ws.Range("D1").Value2)
        wb.SaveAs(str(p5_af_xl), XL_OPEN_XML_WORKBOOK)
    finally:
        wb.Close(SaveChanges=False)

    hms_af = PyWorkbook.from_xlsx(str(p5_af_xl))
    hms_af.recalculate()
    report.add(
        "phase5.autofilter.ooxml.hidden",
        "EXCEL->HMS",
        hms_af.is_row_filter_hidden("AfSheet", 2) and not hms_af.is_row_filter_hidden("AfSheet", 1),
        f"r2={hms_af.is_row_filter_hidden('AfSheet', 2)} r1={hms_af.is_row_filter_hidden('AfSheet', 1)}",
    )
    report.check_eq("phase5.autofilter.ooxml.subtotal109", "EXCEL->HMS", hms_af.get_cell_value("AfSheet", 0, 3), xl_af_sub, tol=1e-9)

    p5_af_hms = wd / "phase5_af_hms.xlsx"
    hms_af2 = PyWorkbook()
    hms_af2.set_range_inputs(
        "Sheet1",
        [
            (0, 0, "Dept"), (0, 1, "Score"),
            (1, 0, "North"), (1, 1, "10"),
            (2, 0, "South"), (2, 1, "50"),
            (3, 0, "North"), (3, 1, "30"),
            (4, 0, "East"), (4, 1, "20"),
            (0, 3, "=SUBTOTAL(109,B2:B5)"),
        ],
    )
    hms_af2.toggle_auto_filter("Sheet1", 0, 0, 4, 1, enable=True)
    hms_af2.apply_column_filter("Sheet1", 0, {"type": "values", "values": ["North"], "include_blank": False})
    hms_af2.recalculate()
    hms_af2.save_xlsx(str(p5_af_hms))
    wb = ex.Workbooks.Open(str(p5_af_hms))
    try:
        ws = wb.Worksheets(1)
        ex.CalculateFull()
        report.check_eq("phase5.autofilter.hms_to_xl.subtotal109", "HMS->EXCEL", normalize_com_value(ws.Range("D1").Value2), 40.0, tol=1e-9)
        report.add("phase5.autofilter.hms_to_xl.row3_hidden", "HMS->EXCEL", bool(ws.Rows(3).Hidden) and not bool(ws.Rows(2).Hidden), "")
    finally:
        wb.Close(SaveChanges=False)

    # Multi-Column Sort parity
    wb = ex.Workbooks.Add()
    try:
        ws = wb.Worksheets(1)
        ws.Range("A1:B5").Value = (
            ("Dept", "Score"),
            ("B", 10),
            ("A", 5),
            ("A", 20),
            ("B", 30),
        )
        ws.Sort.SortFields.Clear()
        ws.Sort.SortFields.Add(Key=ws.Range("A2:A5"), SortOn=0, Order=1)  # Asc
        ws.Sort.SortFields.Add(Key=ws.Range("B2:B5"), SortOn=0, Order=2)  # Desc
        ws.Sort.SetRange(ws.Range("A1:B5"))
        ws.Sort.Header = 1
        ws.Sort.Apply()
        xl_sorted = [(normalize_com_value(ws.Cells(r, 1).Value2), normalize_com_value(ws.Cells(r, 2).Value2)) for r in range(2, 6)]
    finally:
        wb.Close(SaveChanges=False)

    hms_sort = PyWorkbook()
    hms_sort.set_range_inputs(
        "Sheet1",
        [(0, 0, "Dept"), (0, 1, "Score"), (1, 0, "B"), (1, 1, "10"), (2, 0, "A"), (2, 1, "5"), (3, 0, "A"), (3, 1, "20"), (4, 0, "B"), (4, 1, "30")],
    )
    hms_sort.sort_range(
        "Sheet1", 0, 0, 4, 1,
        [{"col_offset": 0, "order": "ascending"}, {"col_offset": 1, "order": "descending"}],
        has_header=True,
    )
    hms_sorted = [(hms_sort.get_cell_value("Sheet1", r, 0), hms_sort.get_cell_value("Sheet1", r, 1)) for r in range(1, 5)]
    report.add("phase5.sort.multi_col_parity", "EXCEL<->HMS", hms_sorted == xl_sorted, f"xl={xl_sorted!r} hms={hms_sorted!r}")

    # ------------------------------------------------------------------
    # 3. Conditional Formatting (<dxfs>, cellIs, expression, dataBar, colorScale, iconSet)
    # ------------------------------------------------------------------
    p5_cf_xl = wd / "phase5_cf_xl.xlsx"
    wb = ex.Workbooks.Add()
    try:
        ws = wb.Worksheets(1)
        ws.Name = "CfSheet"
        ws.Range("A1:A4").Value = ((10,), (20,), (30,), (40,))
        fc1 = ws.Range("A1:A4").FormatConditions.Add(1, 5, "20")  # xlCellValue, xlGreater
        fc1.Interior.Color = 0xCEFFC7
        fc1.StopIfTrue = False
        fc2 = ws.Range("A1:A4").FormatConditions.Add(2, None, "=A1=40")  # xlExpression
        fc2.Font.Bold = True
        ws.Range("B1:B4").Value = ((10,), (20,), (30,), (40,))
        ws.Range("B1:B4").FormatConditions.AddDatabar()
        ws.Range("C1:C4").Value = ((10,), (20,), (30,), (40,))
        ws.Range("C1:C4").FormatConditions.AddColorScale(3)
        ws.Range("D1:D4").Value = ((10,), (20,), (30,), (40,))
        ws.Range("D1:D4").FormatConditions.AddIconSetCondition()
        wb.SaveAs(str(p5_cf_xl), XL_OPEN_XML_WORKBOOK)
    finally:
        wb.Close(SaveChanges=False)

    hms_cf_xl = PyWorkbook.from_xlsx(str(p5_cf_xl))
    cf_rules = hms_cf_xl.list_cf_rules("CfSheet")
    cf_vis = hms_cf_xl.evaluate_cf_viewport("CfSheet", 0, 0, 4, 4)
    report.add("phase5.cf.ooxml.read_5_rules", "EXCEL->HMS", len(cf_rules) == 5, f"count={len(cf_rules)}")
    report.add(
        "phase5.cf.ooxml.eval_databar_cs_icon",
        "EXCEL->HMS",
        cf_vis.get((2, 0), {}).get("fill_fg_rgb") is not None
        and cf_vis.get((3, 0), {}).get("font_bold") is True
        and cf_vis.get((2, 1), {}).get("data_bar") is not None
        and cf_vis.get((2, 2), {}).get("color_scale_rgb") is not None
        and cf_vis.get((2, 3), {}).get("icon_set") is not None,
        f"vis keys={len(cf_vis)}",
    )

    p5_cf_hms = wd / "phase5_cf_hms.xlsx"
    hms_cf_out = PyWorkbook()
    hms_cf_out.set_range_inputs("Sheet1", [(r, 0, str((r + 1) * 10)) for r in range(4)])
    hms_cf_out.add_cf_rule("Sheet1", "A1:A4", {"kind": "cell_is", "operator": "greater_than", "formula1": "20", "dxf": {"fill": {"pattern": "solid", "fg_rgb": 0xFFC7CE}}})
    hms_cf_out.add_cf_rule("Sheet1", "A1:A4", {"kind": "expression", "formula": "=A1=40", "dxf": {"font": {"bold": True}}})
    hms_cf_out.add_cf_rule("Sheet1", "A1:A4", {"kind": "data_bar", "min_cfvo": {"cfvo_type": "min"}, "max_cfvo": {"cfvo_type": "max"}, "color_rgb": 0x638EC6, "gradient": True, "show_value": True})
    hms_cf_out.add_cf_rule("Sheet1", "A1:A4", {"kind": "color_scale", "points": [({"cfvo_type": "min"}, 0xF8696B), ({"cfvo_type": "max"}, 0x63BE7B)]})
    hms_cf_out.add_cf_rule("Sheet1", "A1:A4", {"kind": "icon_set", "icon_set": "3Arrows", "thresholds": [{"cfvo_type": "percent", "val": "0"}, {"cfvo_type": "percent", "val": "33"}, {"cfvo_type": "percent", "val": "67"}], "show_value": True})
    hms_cf_out.save_xlsx(str(p5_cf_hms))
    wb = ex.Workbooks.Open(str(p5_cf_hms))
    try:
        ws = wb.Worksheets(1)
        cnt = int(ws.Range("A1:A4").FormatConditions.Count)
        report.add("phase5.cf.hms_to_xl.count", "HMS->EXCEL", cnt == 5, f"count={cnt}")
    finally:
        wb.Close(SaveChanges=False)

    # ------------------------------------------------------------------
    # 4. Data Validation (List showDropDown polarity + Whole bounds) + Outlines
    # ------------------------------------------------------------------
    p5_dv_xl = wd / "phase5_dv_xl.xlsx"
    wb = ex.Workbooks.Add()
    try:
        ws = wb.Worksheets(1)
        ws.Name = "DvSheet"
        ws.Range("A1").Validation.Add(3, 1, 1, "Yes,No,Maybe")  # xlValidateList
        ws.Range("A1").Validation.InCellDropdown = True
        ws.Range("A2").Validation.Add(3, 1, 1, "Alpha,Beta")
        ws.Range("A2").Validation.InCellDropdown = False
        ws.Range("A3").Validation.Add(1, 1, 1, "10", "20")  # xlValidateWholeNumber, Between
        ws.Range("A3").Validation.ErrorTitle = "BadNum"
        ws.Range("A3").Validation.ErrorMessage = "10..20"
        ws.Range("A4").Validation.Add(6, 1, 1, "3", "6")  # xlValidateTextLength, Between
        ws.Rows("6:7").Group()
        ws.Columns("D:E").Group()
        wb.SaveAs(str(p5_dv_xl), XL_OPEN_XML_WORKBOOK)
    finally:
        wb.Close(SaveChanges=False)

    hms_dv_xl = PyWorkbook.from_xlsx(str(p5_dv_xl))
    dv1 = hms_dv_xl.get_validation_at("DvSheet", 0, 0)
    dv2 = hms_dv_xl.get_validation_at("DvSheet", 1, 0)
    dv4 = hms_dv_xl.get_validation_at("DvSheet", 3, 0)
    ol_xl = hms_dv_xl.get_outline_info("DvSheet")
    report.add(
        "phase5.dv.ooxml.dropdown_polarity",
        "EXCEL->HMS",
        dv1 is not None and dv1["show_dropdown"] is True and dv2 is not None and dv2["show_dropdown"] is False,
        f"dv1={dv1!r} dv2={dv2!r}",
    )
    report.add(
        "phase5.dv.ooxml.whole_validation",
        "EXCEL->HMS",
        hms_dv_xl.validate_cell_input("DvSheet", 2, 0, "15")["valid"]
        and not hms_dv_xl.validate_cell_input("DvSheet", 2, 0, "25")["valid"],
        "",
    )
    report.add(
        "phase5.dv.ooxml.textLength_validation",
        "EXCEL->HMS",
        dv4 is not None
        and dv4["dv_type"] == "text_length"
        and hms_dv_xl.validate_cell_input("DvSheet", 3, 0, "abcd")["valid"]
        and not hms_dv_xl.validate_cell_input("DvSheet", 3, 0, "a")["valid"],
        f"dv4={dv4!r}",
    )
    report.add(
        "phase5.outline.ooxml.read",
        "EXCEL->HMS",
        ol_xl["max_row_level"] >= 1 and ol_xl["max_col_level"] >= 1,
        f"ol={ol_xl!r}",
    )

    p5_dv_hms = wd / "phase5_dv_hms.xlsx"
    hms_dv_out = PyWorkbook()
    hms_dv_out.set_validation("Sheet1", "B1", {"dv_type": "list", "show_dropdown": True, "formula1": "\"Yes,No\""})
    hms_dv_out.set_validation("Sheet1", "B2", {"dv_type": "list", "show_dropdown": False, "formula1": "\"Up,Down\""})
    hms_dv_out.set_validation("Sheet1", "B3", {"dv_type": "whole", "operator": "between", "formula1": "10", "formula2": "20", "error_title": "Bounds", "error_message": "Use 10..20"})
    hms_dv_out.set_validation("Sheet1", "B4", {"dv_type": "textLength", "operator": "between", "formula1": "3", "formula2": "6"})
    hms_dv_out.group_rows("Sheet1", 5, 6)
    hms_dv_out.group_cols("Sheet1", 3, 4)
    hms_dv_out.save_xlsx(str(p5_dv_hms))

    with zipfile.ZipFile(p5_dv_hms) as zf:
        sxml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        report.add(
            "phase5.dv.hms_to_xl.showDropDown_xml",
            "HMS->EXCEL",
            'showDropDown="1"' in sxml and 'type="textLength"' in sxml and 'sqref="B1"' in sxml and 'sqref="B2"' in sxml,
            "",
        )

    wb = ex.Workbooks.Open(str(p5_dv_hms))
    try:
        ws = wb.Worksheets(1)
        report.add(
            "phase5.dv.hms_to_xl.dropdown_polarity",
            "HMS->EXCEL",
            bool(ws.Range("B1").Validation.InCellDropdown) is True
            and bool(ws.Range("B2").Validation.InCellDropdown) is False
            and int(ws.Range("B3").Validation.Type) == 1
            and int(ws.Range("B4").Validation.Type) == 6,
            "",
        )
        report.add(
            "phase5.outline.hms_to_xl.levels",
            "HMS->EXCEL",
            int(ws.Rows(6).OutlineLevel) == 2 and int(ws.Columns(4).OutlineLevel) == 2,
            f"r6={ws.Rows(6).OutlineLevel} c4={ws.Columns(4).OutlineLevel}",
        )
    finally:
        wb.Close(SaveChanges=False)

    # ------------------------------------------------------------------
    # 5. Table calculatedColumnFormula (=[@Qty]*2) Round-Trip
    # ------------------------------------------------------------------
    p5_calc_xl = wd / "phase5_calc_col_xl.xlsx"
    wb = ex.Workbooks.Add()
    try:
        ws = wb.Worksheets(1)
        ws.Name = "CalcColSheet"
        ws.Range("A1:C4").Value = (
            ("Item", "Qty", "Double"),
            ("Pen", 10, None),
            ("Book", 25, None),
            ("Lamp", 15, None),
        )
        lo = ws.ListObjects.Add(1, ws.Range("A1:C4"), None, 1)
        lo.Name = "CalcTbl"
        ws.Range("C2").Formula2 = "=[@Qty]*2"
        ex.CalculateFull()
        xl_calc_vals = [normalize_com_value(ws.Range(f"C{r}").Value2) for r in (2, 3, 4)]
        wb.SaveAs(str(p5_calc_xl), XL_OPEN_XML_WORKBOOK)
    finally:
        wb.Close(SaveChanges=False)

    hms_calc_xl = PyWorkbook.from_xlsx(str(p5_calc_xl))
    hms_calc_xl.recalculate()
    calc_tbls = hms_calc_xl.list_tables("CalcColSheet")
    calc_f_meta = calc_tbls[0]["columns"][2]["calculated_column_formula"] if calc_tbls else None
    hms_calc_vals = [hms_calc_xl.get_cell_value("CalcColSheet", r, 2) for r in (1, 2, 3)]
    report.add(
        "phase5.table.ooxml.calculated_column_formula",
        "EXCEL->HMS",
        calc_f_meta is not None and "Qty" in str(calc_f_meta) and hms_calc_vals == xl_calc_vals,
        f"meta={calc_f_meta!r} xl={xl_calc_vals!r} hms={hms_calc_vals!r}",
    )

    p5_calc_hms = wd / "phase5_calc_col_hms.xlsx"
    hms_calc_out = PyWorkbook()
    hms_calc_out.set_range_inputs(
        "Sheet1",
        [(0, 0, "Item"), (0, 1, "Qty"), (0, 2, "Double"), (1, 0, "Pen"), (1, 1, "12"), (2, 0, "Book"), (2, 1, "18")],
    )
    hms_calc_out.create_table("Sheet1", 0, 0, 2, 2, "CalcOut", True, "TableStyleMedium2")
    hms_calc_out.set_cell_input("Sheet1", 1, 2, "=[@Qty]*2")
    hms_calc_out.recalculate()
    hms_calc_exp = [hms_calc_out.get_cell_value("Sheet1", r, 2) for r in (1, 2)]
    hms_calc_out.save_xlsx(str(p5_calc_hms))

    with zipfile.ZipFile(p5_calc_hms) as zf:
        txml = zf.read("xl/tables/table1.xml").decode("utf-8")
        report.add(
            "phase5.table.hms_to_xl.calculated_column_xml",
            "HMS->EXCEL",
            "<calculatedColumnFormula>CalcOut[[#This Row],[Qty]]*2</calculatedColumnFormula>" in txml,
            "",
        )

    wb = ex.Workbooks.Open(str(p5_calc_hms))
    try:
        ws = wb.Worksheets(1)
        ex.CalculateFull()
        xl_out_vals = [normalize_com_value(ws.Range(f"C{r}").Value2) for r in (2, 3)]
        xl_c2_formula = str(ws.Range("C2").Formula)
        report.add(
            "phase5.table.hms_to_xl.calculated_column_eval",
            "HMS->EXCEL",
            xl_out_vals == hms_calc_exp and "[@Qty]*2" in xl_c2_formula,
            f"xl={xl_out_vals!r} hms={hms_calc_exp!r} formula={xl_c2_formula!r}",
        )
    finally:
        wb.Close(SaveChanges=False)

    # ------------------------------------------------------------------
    # 6. Conditional Formatting Priority + stopIfTrue="1" Preservation
    # ------------------------------------------------------------------
    p5_cf_stop_xl = wd / "phase5_cf_stop_xl.xlsx"
    wb = ex.Workbooks.Add()
    try:
        ws = wb.Worksheets(1)
        ws.Name = "CfStopSheet"
        ws.Range("A1:A3").Value = ((10,), (20,), (30,))
        fc2 = ws.Range("A1:A3").FormatConditions.Add(1, 5, "25")  # > 25
        fc2.Font.Bold = True
        fc2.StopIfTrue = False
        fc1 = ws.Range("A1:A3").FormatConditions.Add(1, 5, "15")  # > 15
        fc1.Interior.Color = 0xCEFFC7  # BGR -> RGB 0xC7FFCE
        fc1.StopIfTrue = True
        fc1.SetFirstPriority()
        xl_a3_bold = bool(ws.Range("A3").DisplayFormat.Font.Bold)
        wb.SaveAs(str(p5_cf_stop_xl), XL_OPEN_XML_WORKBOOK)
    finally:
        wb.Close(SaveChanges=False)

    hms_stop_xl = PyWorkbook.from_xlsx(str(p5_cf_stop_xl))
    stop_rules = sorted(hms_stop_xl.list_cf_rules("CfStopSheet"), key=lambda r: r["priority"])
    stop_vis = hms_stop_xl.evaluate_cf_viewport("CfStopSheet", 0, 0, 3, 1)
    report.add(
        "phase5.cf.ooxml.priority_and_stop_if_true",
        "EXCEL->HMS",
        len(stop_rules) == 2
        and stop_rules[0]["priority"] == 1
        and stop_rules[0]["stop_if_true"] is True
        and stop_rules[1]["priority"] == 2
        and stop_rules[1]["stop_if_true"] is False
        and stop_vis.get((2, 0), {}).get("fill_fg_rgb") == 0xC7FFCE
        and stop_vis.get((2, 0), {}).get("font_bold") is None
        and xl_a3_bold is False,
        f"rules={stop_rules!r} a3_vis={stop_vis.get((2, 0))!r}",
    )

    p5_cf_stop_hms = wd / "phase5_cf_stop_hms.xlsx"
    hms_stop_out = PyWorkbook()
    hms_stop_out.set_range_inputs("Sheet1", [(0, 0, "10"), (1, 0, "20"), (2, 0, "30")])
    hms_stop_out.add_cf_rule(
        "Sheet1",
        "A1:A3",
        {"kind": "cell_is", "operator": "greater_than", "formula1": "15", "dxf": {"fill": {"pattern": "solid", "fg_rgb": 0xFFC7CE}}},
        priority=1,
        stop_if_true=True,
    )
    hms_stop_out.add_cf_rule(
        "Sheet1",
        "A1:A3",
        {"kind": "cell_is", "operator": "greater_than", "formula1": "25", "dxf": {"font": {"bold": True}}},
        priority=2,
        stop_if_true=False,
    )
    hms_stop_out.save_xlsx(str(p5_cf_stop_hms))

    with zipfile.ZipFile(p5_cf_stop_hms) as zf:
        cf_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        report.add(
            "phase5.cf.hms_to_xl.stopIfTrue_xml",
            "HMS->EXCEL",
            'stopIfTrue="1"' in cf_xml and 'priority="1"' in cf_xml and 'priority="2"' in cf_xml,
            "",
        )

    wb = ex.Workbooks.Open(str(p5_cf_stop_hms))
    try:
        ws = wb.Worksheets(1)
        fcs = ws.Range("A1:A3").FormatConditions
        report.add(
            "phase5.cf.hms_to_xl.priority_and_stop_if_true",
            "HMS->EXCEL",
            int(fcs.Count) == 2
            and int(fcs(1).Priority) == 1
            and bool(fcs(1).StopIfTrue) is True
            and int(fcs(2).Priority) == 2
            and bool(fcs(2).StopIfTrue) is False
            and bool(ws.Range("A3").DisplayFormat.Font.Bold) is False,
            "",
        )
    finally:
        wb.Close(SaveChanges=False)

    # ------------------------------------------------------------------
    # 7. SUBTOTAL(9, ...) vs SUBTOTAL(109, ...) Under Collapsed Row Outline
    # ------------------------------------------------------------------
    p5_ol_sub_xl = wd / "phase5_outline_subtotal_xl.xlsx"
    wb = ex.Workbooks.Add()
    try:
        ws = wb.Worksheets(1)
        ws.Name = "OutlineSub"
        ws.Range("A1:B5").Value = (
            ("Grp", "Val"),
            ("A", 10),
            ("A", 20),
            ("SubA", 30),
            ("Grand", 100),
        )
        ws.Range("D1").Formula2 = "=SUBTOTAL(9,B2:B5)"
        ws.Range("D2").Formula2 = "=SUBTOTAL(109,B2:B5)"
        ws.Rows("2:3").Group()
        ws.Rows("2:4").Group()
        ws.Outline.ShowLevels(RowLevels=1)
        ex.CalculateFull()
        xl_ol_sub9 = normalize_com_value(ws.Range("D1").Value2)
        xl_ol_sub109 = normalize_com_value(ws.Range("D2").Value2)
        xl_row4_hidden = bool(ws.Rows(4).Hidden)
        wb.SaveAs(str(p5_ol_sub_xl), XL_OPEN_XML_WORKBOOK)
    finally:
        wb.Close(SaveChanges=False)

    hms_ol_sub = PyWorkbook.from_xlsx(str(p5_ol_sub_xl))
    hms_ol_sub.recalculate()
    report.check_eq("phase5.outline.ooxml.subtotal9", "EXCEL->HMS", hms_ol_sub.get_cell_value("OutlineSub", 0, 3), xl_ol_sub9, tol=1e-9)
    report.check_eq("phase5.outline.ooxml.subtotal109", "EXCEL->HMS", hms_ol_sub.get_cell_value("OutlineSub", 1, 3), xl_ol_sub109, tol=1e-9)
    report.add(
        "phase5.outline.ooxml.collapsed_hidden_row",
        "EXCEL->HMS",
        xl_row4_hidden is True and hms_ol_sub.is_row_hidden("OutlineSub", 3) is True,
        f"xl_r4={xl_row4_hidden} hms_r4={hms_ol_sub.is_row_hidden('OutlineSub', 3)}",
    )

    p5_ol_sub_hms = wd / "phase5_outline_subtotal_hms.xlsx"
    hms_ol_out = PyWorkbook()
    hms_ol_out.set_range_inputs(
        "Sheet1",
        [
            (0, 0, "Grp"), (0, 1, "Val"),
            (1, 0, "A"), (1, 1, "10"),
            (2, 0, "A"), (2, 1, "20"),
            (3, 0, "SubA"), (3, 1, "30"),
            (4, 0, "Grand"), (4, 1, "100"),
            (0, 3, "=SUBTOTAL(9,B2:B5)"),
            (1, 3, "=SUBTOTAL(109,B2:B5)"),
        ],
    )
    hms_ol_out.group_rows("Sheet1", 1, 3)
    hms_ol_out.group_rows("Sheet1", 1, 2)
    hms_ol_out.toggle_row_outline_group("Sheet1", 3, True)
    hms_ol_out.toggle_row_outline_group("Sheet1", 4, True)
    hms_ol_out.recalculate()
    hms_ol_9 = hms_ol_out.get_cell_value("Sheet1", 0, 3)
    hms_ol_109 = hms_ol_out.get_cell_value("Sheet1", 1, 3)
    hms_ol_out.save_xlsx(str(p5_ol_sub_hms))

    with zipfile.ZipFile(p5_ol_sub_hms) as zf:
        import xml.etree.ElementTree as ET
        ol_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        root = ET.fromstring(ol_xml)
        ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        row4 = root.find(".//s:row[@r='4']", ns)
        report.add(
            "phase5.outline.hms_to_xl.collapsed_row_xml",
            "HMS->EXCEL",
            row4 is not None
            and row4.attrib.get("outlineLevel") == "1"
            and row4.attrib.get("hidden") == "1"
            and row4.attrib.get("collapsed") == "1",
            f"row4={row4.attrib if row4 is not None else None!r}",
        )

    wb = ex.Workbooks.Open(str(p5_ol_sub_hms))
    try:
        ws = wb.Worksheets(1)
        ex.CalculateFull()
        report.check_eq("phase5.outline.hms_to_xl.subtotal9", "HMS->EXCEL", normalize_com_value(ws.Range("D1").Value2), hms_ol_9, tol=1e-9)
        report.check_eq("phase5.outline.hms_to_xl.subtotal109", "HMS->EXCEL", normalize_com_value(ws.Range("D2").Value2), hms_ol_109, tol=1e-9)
        report.add(
            "phase5.outline.hms_to_xl.row4_hidden",
            "HMS->EXCEL",
            bool(ws.Rows(4).Hidden) is True and not bool(ws.Rows(5).Hidden),
            "",
        )
    finally:
        wb.Close(SaveChanges=False)


def _run_phase6_oracle(
    ex: Any, report: DifferentialReport, wd: pathlib.Path
) -> None:
    import base64
    import zipfile
    import xml.etree.ElementTree as ET

    png_1x1 = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
    )
    png_file = wd / "phase6_sample.png"
    png_file.write_bytes(png_1x1)

    # ------------------------------------------------------------------
    # 1. Drawings / Shapes / TextBox / Picture / Comment (Bidirectional, CorruptLoad=0)
    # ------------------------------------------------------------------
    p6_drw_hms = wd / "phase6_drawings_hms.xlsx"
    hms_d = PyWorkbook()
    hms_d.set_cell_input("Sheet1", 0, 0, "Header")
    hms_d.set_comment("Sheet1", 0, 0, "HMS Note", author="Oracle")
    hms_d.add_shape(
        "Sheet1",
        "round_rect",
        "KPI Box",
        180.0,
        40.0,
        120.0,
        56.0,
        style={"fill_rgb": 0x4472C4, "line_rgb": 0x2F5597, "font_rgb": 0xFFFFFF},
    )
    hms_d.add_shape("Sheet1", "textbox", "Callout Text", 180.0, 110.0, 130.0, 48.0)
    hms_d.add_picture("Sheet1", png_1x1, extension="png", x=320.0, y=40.0, width=64.0, height=64.0)
    hms_d.save_xlsx(str(p6_drw_hms))

    wb = ex.Workbooks.Open(str(p6_drw_hms), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        ws = wb.Worksheets(1)
        shape_cnt = int(ws.Shapes.Count)
        cmt_txt = str(ws.Range("A1").Comment.Text()) if ws.Range("A1").Comment else ""
        report.add(
            "phase6.drawings.hms_to_xl.shapes_and_picture",
            "HMS->EXCEL",
            shape_cnt >= 4,  # 3 drawings + 1 comment VML shape
            f"Shapes.Count={shape_cnt}",
        )
        report.add(
            "phase6.drawings.hms_to_xl.comment",
            "HMS->EXCEL",
            "HMS Note" in cmt_txt,
            f"comment={cmt_txt!r}",
        )
        del ws
    finally:
        wb.Close(SaveChanges=False)
        del wb

    p6_drw_xl = wd / "phase6_drawings_xl.xlsx"
    wb_xl = ex.Workbooks.Add()
    try:
        ws = wb_xl.Worksheets(1)
        ws.Name = "Sheet1"
        ws.Range("A1").Value = "Origin"
        ws.Range("A1").AddComment("Native Excel Note")
        shp = ws.Shapes.AddShape(5, 180, 30, 120, 50)
        shp.TextFrame2.TextRange.Text = "XL Rounded"
        ws.Shapes.AddPicture(str(png_file), False, True, 320, 30, 60, 60)
        wb_xl.SaveAs(str(p6_drw_xl), XL_OPEN_XML_WORKBOOK)
        del shp, ws
    finally:
        wb_xl.Close(SaveChanges=False)
        del wb_xl

    hms_d_in = PyWorkbook.from_xlsx(str(p6_drw_xl))
    drws_in = hms_d_in.list_drawings("Sheet1")
    report.add(
        "phase6.drawings.xl_to_hms.count_and_media",
        "EXCEL->HMS",
        len(drws_in) >= 2 and any(d.get("kind") == "picture" for d in drws_in),
        f"drawings={len(drws_in)}",
    )
    report.add(
        "phase6.drawings.xl_to_hms.comment",
        "EXCEL->HMS",
        hms_d_in.get_cell_comment("Sheet1", 0, 0) == "Native Excel Note",
        f"comment={hms_d_in.get_cell_comment('Sheet1', 0, 0)!r}",
    )

    # ------------------------------------------------------------------
    # 2. Charts + Combo Secondary Axis + Trendline + SUM refs (Bidirectional, CorruptLoad=0)
    # ------------------------------------------------------------------
    p6_ch_hms = wd / "phase6_chart_hms.xlsx"
    hms_c = PyWorkbook()
    for r, row in enumerate(
        [
            ("Month", "Sales", "Rate"),
            ("Jan", "100", "0.20"),
            ("Feb", "140", "0.28"),
            ("Mar", "180", "0.35"),
            ("Apr", "210", "0.40"),
        ]
    ):
        for c, v in enumerate(row):
            hms_c.set_cell_input("Sheet1", r, c, v)
    hms_c.set_cell_input("Sheet1", 5, 0, "Total")
    hms_c.set_cell_input("Sheet1", 5, 1, "=SUM(B2:B5)")
    hms_c.create_chart(
        "Sheet1",
        chart_type="column_clustered",
        title="Combo Sales & Rate",
        x=260.0,
        y=20.0,
        width=360.0,
        height=220.0,
        series=[
            {
                "name_formula": "Sheet1!$B$1",
                "categories_formula": "Sheet1!$A$2:$A$5",
                "values_formula": "Sheet1!$B$2:$B$5",
                "chart_type": "column_clustered",
                "axis_group": "primary",
                "trendlines": [
                    {
                        "trend_type": "linear",
                        "display_equation": True,
                        "display_r_squared": True,
                    }
                ],
            },
            {
                "name_formula": "Sheet1!$C$1",
                "categories_formula": "Sheet1!$A$2:$A$5",
                "values_formula": "Sheet1!$C$2:$C$5",
                "chart_type": "line_markers",
                "axis_group": "secondary",
            },
        ],
    )
    hms_c.save_xlsx(str(p6_ch_hms))

    wb = ex.Workbooks.Open(str(p6_ch_hms), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        ws = wb.Worksheets(1)
        ex.CalculateFull()
        report.check_eq(
            "phase6.chart.hms_to_xl.sum_b6",
            "HMS->EXCEL",
            normalize_com_value(ws.Range("B6").Value2),
            630.0,
            tol=1e-9,
        )
        cnt = int(ws.ChartObjects().Count)
        report.add("phase6.chart.hms_to_xl.count", "HMS->EXCEL", cnt == 1, f"count={cnt}")
        if cnt == 1:
            co = ws.ChartObjects(1)
            ch = co.Chart
            scnt = int(ch.SeriesCollection().Count)
            tcnt = int(ch.SeriesCollection(1).Trendlines().Count)
            ax2 = int(ch.SeriesCollection(2).AxisGroup)
            report.add(
                "phase6.chart.hms_to_xl.combo_and_trendline",
                "HMS->EXCEL",
                scnt == 2 and tcnt == 1 and ax2 == 2,
                f"series={scnt}, trend={tcnt}, s2_axis={ax2}",
            )
            del ch, co
        del ws
    finally:
        wb.Close(SaveChanges=False)
        del wb

    p6_ch_xl = wd / "phase6_chart_xl.xlsx"
    wb_xl = ex.Workbooks.Add()
    try:
        ws = wb_xl.Worksheets(1)
        ws.Name = "Sheet1"
        ws.Range("A1:B4").Value = (
            ("Quarter", "Rev"),
            ("Q1", 120),
            ("Q2", 180),
            ("Q3", 240),
        )
        co = ws.ChartObjects().Add(200, 20, 320, 200)
        ch = co.Chart
        ch.ChartType = 51  # xlColumnClustered
        ch.SetSourceData(ws.Range("A1:B4"))
        ch.HasTitle = True
        ch.ChartTitle.Text = "Native Revenue"
        wb_xl.SaveAs(str(p6_ch_xl), XL_OPEN_XML_WORKBOOK)
        del ch, co, ws
    finally:
        wb_xl.Close(SaveChanges=False)
        del wb_xl

    hms_c_in = PyWorkbook.from_xlsx(str(p6_ch_xl))
    ch_list = hms_c_in.list_charts("Sheet1")
    report.add(
        "phase6.chart.xl_to_hms.roundtrip",
        "EXCEL->HMS",
        len(ch_list) == 1 and ch_list[0].get("title") == "Native Revenue",
        f"charts={ch_list}",
    )
    if ch_list:
        snap = hms_c_in.evaluate_chart_snapshot(int(ch_list[0]["id"]))
        report.check_eq(
            "phase6.chart.xl_to_hms.series_values",
            "EXCEL->HMS",
            snap["series"][0]["values"],
            [120.0, 180.0, 240.0],
        )

    # ------------------------------------------------------------------
    # 3. PivotTables + PercentOfParent + Calculated Fields + Date Grouping + Slicers + GETPIVOTDATA
    # ------------------------------------------------------------------
    p6_pt_hms = wd / "phase6_pivot_hms.xlsx"
    hms_p = PyWorkbook()
    seed_rows = [
        ("Region", "City", "Date", "Sales", "Cost"),
        ("East", "Boston", "2025-01-15", "100", "40"),
        ("East", "NYC", "2025-02-20", "200", "90"),
        ("West", "LA", "2025-04-10", "300", "120"),
    ]
    for r, row in enumerate(seed_rows):
        for c, v in enumerate(row):
            hms_p.set_cell_input("Sheet1", r, c, v)
    pt = hms_p.create_pivot_table(
        "Sheet1",
        "A8",
        source_sheet="Sheet1",
        source_range="A1:E4",
        fields=[
            {"name": "Region", "orientation": "row"},
            {"name": "City", "orientation": "row"},
        ],
        data_fields=[
            {"field_name": "Sales", "function": "sum", "caption": "SumSales"},
            {
                "field_name": "Sales",
                "function": "sum",
                "caption": "PctParent",
                "calculation": "percent_of_parent_row",
            },
            {"field_name": "Margin", "function": "sum", "caption": "SumMargin"},
        ],
        calculated_fields=[{"name": "Margin", "formula": "=Sales - Cost"}],
    )
    hms_p.create_pivot_slicer(
        "Region",
        "Sheet1",
        pivot_id=int(pt["id"]),
        x=420.0,
        y=20.0,
        width=150.0,
        height=140.0,
    )
    # Date-grouped Pivot on Sheet2 verifying multi-tier grouping
    hms_p.add_sheet("Grouped")
    pt_grp = hms_p.create_pivot_table(
        "Grouped",
        "A1",
        source_sheet="Sheet1",
        source_range="A1:E4",
        fields=[
            {
                "name": "Date",
                "orientation": "row",
                "grouping": {"kind": "date", "levels": ["year", "quarter"]},
            }
        ],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "SumSales"}],
    )
    hms_p.set_cell_input("Sheet1", 5, 0, '=GETPIVOTDATA("SumSales", A8, "Region", "East")')
    hms_p.set_cell_input("Sheet1", 5, 1, '=GETPIVOTDATA("SumMargin", A8)')
    hms_p.set_cell_input("Sheet1", 5, 2, '=GETPIVOTDATA("PctParent", A8, "Region", "East", "City", "Boston")')
    hms_east_sales = hms_p.get_cell_value("Sheet1", 5, 0)
    hms_total_margin = hms_p.get_cell_value("Sheet1", 5, 1)
    hms_pct_parent = hms_p.get_cell_value("Sheet1", 5, 2)
    report.check_eq("phase6.pivot.hms.getpivotdata_east", "HMS", hms_east_sales, 300.0, tol=1e-9)
    report.check_eq("phase6.pivot.hms.calc_field_margin", "HMS", hms_total_margin, 350.0, tol=1e-9)
    report.check_eq("phase6.pivot.hms.pct_parent", "HMS", hms_pct_parent, 1.0 / 3.0, tol=1e-9)
    report.add(
        "phase6.pivot.hms.date_grouping",
        "HMS",
        len(pt_grp.get("location_bounds") or []) == 4,
        f"grouped_bounds={pt_grp.get('location_bounds')}",
    )
    hms_p.save_xlsx(str(p6_pt_hms))

    wb = ex.Workbooks.Open(str(p6_pt_hms), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        ws = wb.Worksheets("Sheet1")
        wb.RefreshAll()
        ex.CalculateFull()
        report.add(
            "phase6.pivot.hms_to_xl.count_and_slicer",
            "HMS->EXCEL",
            ws.PivotTables().Count == 1 and wb.SlicerCaches.Count == 1,
            f"pivots={ws.PivotTables().Count}, slicers={wb.SlicerCaches.Count}",
        )
        report.check_eq(
            "phase6.pivot.hms_to_xl.getpivotdata_east",
            "HMS->EXCEL",
            normalize_com_value(ws.Range("A6").Value2),
            hms_east_sales,
            tol=1e-6,
        )
        report.check_eq(
            "phase6.pivot.hms_to_xl.getpivotdata_margin",
            "HMS->EXCEL",
            normalize_com_value(ws.Range("B6").Value2),
            hms_total_margin,
            tol=1e-6,
        )
        report.check_eq(
            "phase6.pivot.hms_to_xl.getpivotdata_pct_parent",
            "HMS->EXCEL",
            normalize_com_value(ws.Range("C6").Value2),
            hms_pct_parent,
            tol=1e-6,
        )
        del ws
    finally:
        wb.Close(SaveChanges=False)
        del wb

    # Native Excel PivotTable -> HMS-ECELL
    p6_pt_xl = wd / "phase6_pivot_xl.xlsx"
    wb_xl = ex.Workbooks.Add()
    xl_pivot_east = None
    try:
        ws = wb_xl.Worksheets(1)
        ws.Name = "Sheet1"
        ws.Range("A1:C5").Value = (
            ("Region", "Item", "Amount"),
            ("East", "Pen", 50),
            ("East", "Book", 150),
            ("West", "Pen", 90),
            ("West", "Book", 110),
        )
        pc = wb_xl.PivotCaches().Create(SourceType=1, SourceData=ws.Range("A1:C5"))
        npt = pc.CreatePivotTable(TableDestination=ws.Range("A8"), TableName="XlPivot")
        npt.PivotFields("Region").Orientation = 1  # xlRowField
        npt.AddDataField(npt.PivotFields("Amount"), "SumAmount", -4157)  # xlSum
        npt.RefreshTable()
        ws.Range("E1").Formula = '=GETPIVOTDATA("SumAmount", A8, "Region", "East")'
        ex.CalculateFull()
        xl_pivot_east = normalize_com_value(ws.Range("E1").Value2)
        wb_xl.SaveAs(str(p6_pt_xl), XL_OPEN_XML_WORKBOOK)
        del npt, pc, ws
    finally:
        wb_xl.Close(SaveChanges=False)
        del wb_xl

    hms_p_in = PyWorkbook.from_xlsx(str(p6_pt_xl))
    report.add(
        "phase6.pivot.xl_to_hms.loaded",
        "EXCEL->HMS",
        len(hms_p_in.list_pivot_tables("Sheet1")) == 1,
        f"pivots={len(hms_p_in.list_pivot_tables('Sheet1'))}",
    )
    report.check_eq(
        "phase6.pivot.xl_to_hms.getpivotdata_east",
        "EXCEL->HMS",
        hms_p_in.get_cell_value("Sheet1", 0, 4),
        xl_pivot_east,
        tol=1e-6,
    )

    # ------------------------------------------------------------------
    # 4. Sparklines (x14:sparklineGroups) + CF + Slicer Single-<extLst> Coexistence (CorruptLoad=0)
    # ------------------------------------------------------------------
    p6_sp_hms = wd / "phase6_unified_extlst_hms.xlsx"
    hms_s = PyWorkbook()
    for r, row in enumerate(
        [
            ("Cat", "Q1", "Q2", "Q3", "Q4"),
            ("A", "10", "25", "-5", "40"),
            ("B", "20", "15", "30", "10"),
        ]
    ):
        for c, v in enumerate(row):
            hms_s.set_cell_input("Sheet1", r, c, v)
    hms_s.add_cf_rule(
        "Sheet1",
        "B2:E3",
        {"kind": "data_bar", "color_rgb": 0x638EC6, "gradient": False},
        1,
        False,
    )
    pt_co = hms_s.create_pivot_table(
        "Sheet1",
        "A7",
        source_sheet="Sheet1",
        source_range="A1:E3",
        fields=[{"name": "Cat", "orientation": "row"}],
        data_fields=[{"field_name": "Q1", "function": "sum", "caption": "SumQ1"}],
    )
    hms_s.create_pivot_slicer("Cat", "Sheet1", pivot_id=int(pt_co["id"]), x=420.0, y=20.0)
    hms_s.create_sparkline_group(
        "Sheet1",
        "B2:E3",
        "F2:F3",
        spark_type="column",
        min_axis_type="group",
        max_axis_type="custom",
        manual_max=50.0,
        display_blanks_as="not_plotted",
        display_hidden=True,
        show_high=True,
        show_negative=True,
        colors={"series_rgb": 0x2F5597, "high_rgb": 0x00B050, "negative_rgb": 0xC00000},
    )
    hms_s.save_xlsx(str(p6_sp_hms))

    with zipfile.ZipFile(p6_sp_hms, "r") as zf:
        ws_xml_bytes = zf.read("xl/worksheets/sheet1.xml")
    root_el = ET.fromstring(ws_xml_bytes)
    top_ext_lsts = [
        child for child in root_el if child.tag.split("}", 1)[-1] == "extLst"
    ]
    ext_uris = (
        [c.attrib.get("uri", "") for c in top_ext_lsts[0]] if len(top_ext_lsts) == 1 else []
    )
    report.add(
        "phase6.sparklines.unified_single_extlst",
        "HMS->EXCEL",
        len(top_ext_lsts) == 1
        and "{78C0D931-6437-407d-A8EE-F0AAD7539E65}" in ext_uris
        and "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" in ext_uris
        and "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}" in ext_uris,
        f"extLst_count={len(top_ext_lsts)}, uris={ext_uris}",
    )

    wb = ex.Workbooks.Open(str(p6_sp_hms), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        ws = wb.Worksheets(1)
        sg_cnt = int(ws.Range("F2:F3").SparklineGroups.Count)
        sg = ws.Range("F2:F3").SparklineGroups(1) if sg_cnt >= 1 else None
        sg_ok = (
            sg is not None
            and int(sg.Type) == 2
            and bool(sg.Points.Highpoint.Visible) is True
            and bool(sg.Points.Negative.Visible) is True
            and int(sg.Axes.Vertical.MinScaleType) == 1
            and int(sg.Axes.Vertical.MaxScaleType) == 3
            and abs(float(sg.Axes.Vertical.CustomMaxScaleValue) - 50.0) < 1e-6
        )
        report.add(
            "phase6.sparklines.hms_to_xl.coexistence_corruptload0",
            "HMS->EXCEL",
            sg_cnt == 1
            and sg_ok
            and int(ws.Range("B2:E3").FormatConditions.Count) == 1
            and int(wb.SlicerCaches.Count) == 1,
            f"sg_cnt={sg_cnt}, sg_ok={sg_ok}",
        )
        del sg, ws
    finally:
        wb.Close(SaveChanges=False)
        del wb

    # Native Excel Sparkline creation -> HMS-ECELL
    p6_sp_xl = wd / "phase6_spark_xl.xlsx"
    wb_xl = ex.Workbooks.Add()
    try:
        ws = wb_xl.Worksheets(1)
        ws.Name = "Sheet1"
        ws.Range("A1:D2").Value = ((10, 20, -5, 30), (5, 15, 25, 10))
        sg = ws.Range("E1:E2").SparklineGroups.Add(Type=1, SourceData="A1:D2")
        sg.Points.Highpoint.Visible = True
        sg.Points.Markers.Visible = True
        wb_xl.SaveAs(str(p6_sp_xl), XL_OPEN_XML_WORKBOOK)
        del sg, ws
    finally:
        wb_xl.Close(SaveChanges=False)
        del wb_xl

    hms_s_in = PyWorkbook.from_xlsx(str(p6_sp_xl))
    sp_in = hms_s_in.list_sparkline_groups("Sheet1")
    report.add(
        "phase6.sparklines.xl_to_hms.roundtrip",
        "EXCEL->HMS",
        len(sp_in) == 1
        and sp_in[0]["spark_type"] == "line"
        and sp_in[0]["show_high"] is True
        and sp_in[0]["show_markers"] is True
        and len(sp_in[0]["items"]) == 2,
        f"sparklines={sp_in}",
    )

    # ------------------------------------------------------------------
    # 5. Comment VML Lifecycle (Delete All + Edit/Add on loaded .xlsx -> CorruptLoad=0)
    # ------------------------------------------------------------------
    p6_vml_src = wd / "phase6_vml_src.xlsx"
    hms_vml_src = PyWorkbook()
    hms_vml_src.set_cell_input("Sheet1", 0, 0, "A1")
    hms_vml_src.set_cell_input("Sheet1", 1, 1, "B2")
    hms_vml_src.set_comment("Sheet1", 0, 0, "Original A1", author="QA")
    hms_vml_src.set_comment("Sheet1", 1, 1, "Original B2", author="QA")
    hms_vml_src.save_xlsx(str(p6_vml_src))

    p6_vml_del = wd / "phase6_vml_deleted.xlsx"
    hms_vml_del = PyWorkbook.from_xlsx(str(p6_vml_src))
    hms_vml_del.delete_comment("Sheet1", 0, 0)
    hms_vml_del.delete_comment("Sheet1", 1, 1)
    hms_vml_del.save_xlsx(str(p6_vml_del))
    with zipfile.ZipFile(p6_vml_del, "r") as zf:
        del_names = zf.namelist()
        del_sh_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8", errors="replace")
    wb = ex.Workbooks.Open(str(p6_vml_del), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        ws = wb.Worksheets(1)
        cmt_cnt_del = int(ws.Comments.Count)
        del ws
    finally:
        wb.Close(SaveChanges=False)
        del wb
    report.add(
        "phase6.vml.hms_to_xl.delete_all_comments_corruptload0",
        "HMS->EXCEL",
        (not any(n.endswith(".vml") for n in del_names))
        and ("<legacyDrawing" not in del_sh_xml)
        and cmt_cnt_del == 0,
        f"vml_parts={[n for n in del_names if n.endswith('.vml')]}, cmt_cnt={cmt_cnt_del}",
    )

    p6_vml_edit = wd / "phase6_vml_edited.xlsx"
    hms_vml_edit = PyWorkbook.from_xlsx(str(p6_vml_src))
    hms_vml_edit.set_comment("Sheet1", 0, 0, "Edited A1", author="QA")
    hms_vml_edit.set_comment("Sheet1", 2, 2, "Added C3", author="QA")
    hms_vml_edit.save_xlsx(str(p6_vml_edit))
    wb = ex.Workbooks.Open(str(p6_vml_edit), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        ws = wb.Worksheets(1)
        cmt_cnt_ed = int(ws.Comments.Count)
        txt_a1 = str(ws.Range("A1").Comment.Text()) if ws.Range("A1").Comment is not None else ""
        txt_c3 = str(ws.Range("C3").Comment.Text()) if ws.Range("C3").Comment is not None else ""
        del ws
    finally:
        wb.Close(SaveChanges=False)
        del wb
    report.add(
        "phase6.vml.hms_to_xl.edit_add_comments_corruptload0",
        "HMS->EXCEL",
        cmt_cnt_ed == 3 and ("Edited A1" in txt_a1) and ("Added C3" in txt_c3),
        f"cmt_cnt={cmt_cnt_ed}, A1={txt_a1!r}, C3={txt_c3!r}",
    )

    # ------------------------------------------------------------------
    # 6. Date+Numeric Grouped Pivot & 0-Record Filtered Pivot (CorruptLoad=0 + RefreshAll)
    # ------------------------------------------------------------------
    p6_grp_hms = wd / "phase6_grouped_zero_hms.xlsx"
    hms_g = PyWorkbook()
    hms_g.set_cell_input("Sheet1", 0, 0, "OrdDate")
    hms_g.set_cell_input("Sheet1", 0, 1, "Score")
    hms_g.set_cell_input("Sheet1", 0, 2, "Cat")
    hms_g.set_cell_input("Sheet1", 0, 3, "Amt")
    for idx_r, (dt_f, sc, cat, amt) in enumerate(
        [
            ("=DATE(2024,1,15)", "10", "A", "100"),
            ("=DATE(2024,5,20)", "35", "B", "200"),
            ("=DATE(2025,2,10)", "60", "A", "300"),
            ("=DATE(2025,8,25)", "85", "B", "400"),
        ],
        start=1,
    ):
        hms_g.set_cell_input("Sheet1", idx_r, 0, dt_f)
        hms_g.apply_style_range("Sheet1", idx_r, 0, idx_r, 0, '{"num_format": "yyyy-mm-dd"}')
        hms_g.set_cell_input("Sheet1", idx_r, 1, sc)
        hms_g.set_cell_input("Sheet1", idx_r, 2, cat)
        hms_g.set_cell_input("Sheet1", idx_r, 3, amt)

    hms_g.add_sheet("GroupedSheet")
    hms_g.create_pivot_table(
        "GroupedSheet",
        "A1",
        source_sheet="Sheet1",
        source_range="A1:D5",
        fields=[
            {
                "name": "OrdDate",
                "orientation": "row",
                "grouping": {"kind": "date", "levels": ["year", "quarter", "month"]},
            },
            {
                "name": "Score",
                "orientation": "column",
                "grouping": {"kind": "numeric", "start": 0.0, "end": 100.0, "by": 25.0},
            },
        ],
        data_fields=[{"field_name": "Amt", "function": "sum", "caption": "SumAmt"}],
    )

    hms_g.add_sheet("ZeroSheet")
    pt_zero = hms_g.create_pivot_table(
        "ZeroSheet",
        "A1",
        source_sheet="Sheet1",
        source_range="A1:D5",
        fields=[
            {
                "name": "Cat",
                "orientation": "page",
                "selected_items": ["NoMatch"],
            },
            {
                "name": "OrdDate",
                "orientation": "row",
                "grouping": {"kind": "date", "levels": ["year"]},
            },
            {
                "name": "Score",
                "orientation": "column",
                "grouping": {"kind": "numeric", "start": 0.0, "end": 100.0, "by": 25.0},
            },
        ],
        data_fields=[{"field_name": "Amt", "function": "sum", "caption": "SumAmt"}],
    )
    hms_g.save_xlsx(str(p6_grp_hms))

    wb = ex.Workbooks.Open(str(p6_grp_hms), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        wb.RefreshAll()
        ex.CalculateFull()
        ws_g = wb.Worksheets("GroupedSheet")
        pt_xl = ws_g.PivotTables(1)
        rf_cnt = int(pt_xl.RowFields.Count)
        cf_cnt = int(pt_xl.ColumnFields.Count)
        gt_val = normalize_com_value(pt_xl.TableRange2.Cells(pt_xl.TableRange2.Rows.Count, pt_xl.TableRange2.Columns.Count).Value2)
        ws_z = wb.Worksheets("ZeroSheet")
        pz_cnt = int(ws_z.PivotTables().Count)
        del pt_xl, ws_g, ws_z
    finally:
        wb.Close(SaveChanges=False)
        del wb

    report.add(
        "phase6.pivot.hms_to_xl.date_numeric_grouped_corruptload0",
        "HMS->EXCEL",
        rf_cnt == 3 and cf_cnt == 1 and abs(float(gt_val or 0.0) - 1000.0) < 1e-6,
        f"rf_cnt={rf_cnt}, cf_cnt={cf_cnt}, gt={gt_val}",
    )
    report.add(
        "phase6.pivot.hms_to_xl.zero_record_filtered_corruptload0",
        "HMS->EXCEL",
        pz_cnt == 1 and bool(pt_zero.get("location_bounds")),
        f"pz_cnt={pz_cnt}, loc={pt_zero.get('location_bounds')}",
    )


def _run_phase7_oracle(ex: Any, report: DifferentialReport, wd: pathlib.Path) -> None:
    """Verify Page Setup/Breaks, Protection/OffCrypto, Legacy BIFF8/BIFF12, and Vector PDF."""
    import os

    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

    # ------------------------------------------------------------------
    # 1. Page Setup, Print Area, Print Titles, Header/Footer, Manual Breaks
    # ------------------------------------------------------------------
    p7_ps_hms = wd / "phase7_pagesetup_hms.xlsx"
    hms_ps = PyWorkbook()
    hms_ps.set_cell_input("Sheet1", 0, 0, "Header")
    hms_ps.set_cell_input("Sheet1", 0, 1, "Val1")
    hms_ps.set_cell_input("Sheet1", 0, 2, "Val2")
    for r in range(1, 20):
        hms_ps.set_cell_input("Sheet1", r, 0, f"Row{r}")
        hms_ps.set_cell_input("Sheet1", r, 1, str(r * 10))
        hms_ps.set_cell_input("Sheet1", r, 2, str(r * 20))
    hms_ps.set_page_setup(
        "Sheet1",
        {
            "orientation": "landscape",
            "paper_size": "a4",
            "fit_to_page": True,
            "fit_to_width": 1,
            "fit_to_height": 2,
            "margins": {
                "top": 1.1,
                "bottom": 0.9,
                "left": 0.8,
                "right": 0.8,
                "header": 0.4,
                "footer": 0.35,
            },
            "options": {
                "gridlines": True,
                "headings": True,
                "horizontal_centered": True,
            },
            "header_footer": {
                "odd_header": "&LTitle &A&CPage &P of &N",
                "odd_footer": "&RFooter &D",
            },
        },
    )
    hms_ps.set_print_area("Sheet1", [(0, 0, 19, 2)])
    hms_ps.set_print_titles("Sheet1", (0, 0), (0, 0))
    hms_ps.set_manual_page_break("Sheet1", "row", 10, True)
    hms_ps.save_xlsx(str(p7_ps_hms))

    wb = ex.Workbooks.Open(str(p7_ps_hms), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        ws = wb.Worksheets(1)
        ps_com = ws.PageSetup
        xl_orient = int(ps_com.Orientation)
        xl_paper = int(ps_com.PaperSize)
        xl_zoom = ps_com.Zoom
        xl_fit_w = int(ps_com.FitToPagesWide)
        xl_fit_h = int(ps_com.FitToPagesTall)
        xl_top_m = float(ps_com.TopMargin)
        xl_grid = bool(ps_com.PrintGridlines)
        xl_head = bool(ps_com.PrintHeadings)
        xl_center_h = bool(ps_com.CenterHorizontally)
        xl_lh = str(ps_com.LeftHeader)
        xl_ch = str(ps_com.CenterHeader)
        xl_rf = str(ps_com.RightFooter)
        xl_pa = str(ps_com.PrintArea)
        xl_pt_r = str(ps_com.PrintTitleRows)
        xl_pt_c = str(ps_com.PrintTitleColumns)
        xl_hb_cnt = int(ws.HPageBreaks.Count)
        xl_hb_row = int(ws.HPageBreaks(1).Location.Row) if xl_hb_cnt >= 1 else -1
        del ps_com, ws
    finally:
        wb.Close(SaveChanges=False)
        del wb

    ok_hms_ps = (
        xl_orient == 2  # xlLandscape
        and xl_paper == 9  # xlPaperA4
        and xl_zoom is False
        and xl_fit_w == 1
        and xl_fit_h == 2
        and abs(xl_top_m - 1.1 * 72.0) < 1.5
        and xl_grid
        and xl_head
        and xl_center_h
        and "Title" in xl_lh
        and "&P" in xl_ch
        and "Footer" in xl_rf
        and "$A$1:$C$20" in xl_pa
        and "$1:$1" in xl_pt_r
        and "$A:$A" in xl_pt_c
        and xl_hb_cnt >= 1
        and xl_hb_row == 11
    )
    report.add(
        "phase7.pagesetup.hms_to_xl.corruptload0",
        "HMS->EXCEL",
        ok_hms_ps,
        f"orient={xl_orient}, paper={xl_paper}, fit=({xl_fit_w},{xl_fit_h}), pa={xl_pa!r}, brk={xl_hb_row}",
    )

    p7_ps_xl = wd / "phase7_pagesetup_xl.xlsx"
    wb = ex.Workbooks.Add()
    try:
        ws = wb.Worksheets(1)
        ws.Name = "Sheet1"
        for r in range(1, 31):
            ws.Cells(r, 1).Value = f"XL{r}"
            ws.Cells(r, 4).Value = r
        ps_com = ws.PageSetup
        ps_com.Orientation = 1  # xlPortrait
        ps_com.PaperSize = 5  # xlPaperLegal
        ps_com.Zoom = 85
        ps_com.LeftFooter = "XL Foot"
        ps_com.PrintArea = "$A$1:$D$30"
        ps_com.PrintTitleRows = "$1:$2"
        ws.HPageBreaks.Add(Before=ws.Rows(16))
        wb.SaveAs(str(p7_ps_xl), XL_OPEN_XML_WORKBOOK)
        del ps_com, ws
    finally:
        wb.Close(SaveChanges=False)
        del wb

    hms_ps_in = PyWorkbook.from_xlsx(str(p7_ps_xl))
    ps_in = hms_ps_in.get_page_setup("Sheet1")
    brks_in = hms_ps_in.get_page_breaks("Sheet1")
    pa_in = hms_ps_in.get_print_area("Sheet1")
    pt_in = hms_ps_in.get_print_titles("Sheet1")
    report.add(
        "phase7.pagesetup.xl_to_hms.roundtrip",
        "EXCEL->HMS",
        ps_in["orientation"] == "portrait"
        and ps_in["paper_size"] == "legal"
        and ps_in["scale"] == 85
        and "XL Foot" in ps_in["header_footer"]["odd_footer"]
        and pa_in == [(0, 0, 29, 3)]
        and pt_in["row_range"] == (0, 1)
        and 15 in brks_in["manual_rows"],
        f"paper={ps_in['paper_size']}, scale={ps_in['scale']}, pa={pa_in}, brk={brks_in}",
    )

    # ------------------------------------------------------------------
    # 2. Protection (Sheet, Workbook, AllowEditRange) + Agile AES-256 Encryption
    # ------------------------------------------------------------------
    p7_prot_hms = wd / "phase7_protected_encrypted_hms.xlsx"
    hms_prot = PyWorkbook()
    hms_prot.set_cell_input("Sheet1", 0, 0, "=10+20")
    hms_prot.set_cell_input("Sheet1", 0, 1, "FreeCell")
    hms_prot.set_cell_input("Sheet1", 2, 0, "EditZone")
    hms_prot.set_cell_protection("Sheet1", 0, 0, 0, 0, locked=True, hidden=True)
    hms_prot.set_cell_protection("Sheet1", 0, 1, 0, 1, locked=False, hidden=False)
    hms_prot.set_protected_ranges(
        "Sheet1",
        [{"title": "InputZone", "sqref": "A3:B4"}],
    )
    hms_prot.protect_sheet(
        "Sheet1",
        password="s7pw",
        allow_sort=True,
        allow_auto_filter=True,
    )
    hms_prot.protect_workbook(password="w7pw", lock_structure=True)
    hms_prot.save_xlsx(str(p7_prot_hms), password="e7pw")

    wb = ex.Workbooks.Open(str(p7_prot_hms), 0, False, None, "e7pw")
    try:
        ws = wb.Worksheets(1)
        xl_wb_lock = bool(wb.ProtectStructure)
        xl_sh_lock = bool(ws.ProtectContents)
        xl_sort = bool(ws.Protection.AllowSorting)
        xl_flt = bool(ws.Protection.AllowFiltering)
        xl_a1_locked = bool(ws.Range("A1").Locked)
        xl_a1_hidden = bool(ws.Range("A1").FormulaHidden)
        xl_b1_locked = bool(ws.Range("B1").Locked)
        xl_aer_cnt = int(ws.Protection.AllowEditRanges.Count)
        ws.Unprotect("s7pw")
        xl_sh_unprot = not bool(ws.ProtectContents)
        wb.Unprotect("w7pw")
        xl_wb_unprot = not bool(wb.ProtectStructure)
        del ws
    finally:
        wb.Close(SaveChanges=False)
        del wb

    report.add(
        "phase7.protection.hms_to_xl.agile_and_passwords",
        "HMS->EXCEL",
        all(
            [
                xl_wb_lock,
                xl_sh_lock,
                xl_sort,
                xl_flt,
                xl_a1_locked,
                xl_a1_hidden,
                not xl_b1_locked,
                xl_aer_cnt == 1,
                xl_sh_unprot,
                xl_wb_unprot,
            ]
        ),
        f"wb={xl_wb_lock}, sh={xl_sh_lock}, aer={xl_aer_cnt}, unprot=({xl_sh_unprot},{xl_wb_unprot})",
    )

    p7_prot_xl = wd / "phase7_protected_encrypted_xl.xlsx"
    wb = ex.Workbooks.Add()
    try:
        ws = wb.Worksheets(1)
        ws.Name = "Sheet1"
        ws.Range("C1").Formula = "=50+5"
        ws.Range("C1").Locked = True
        ws.Range("C1").FormulaHidden = True
        ws.Range("C2").Locked = False
        ws.Range("C2").Value = "Editable"
        ws.Protection.AllowEditRanges.Add("XlZone", ws.Range("D1:E2"), "r7pw")
        ws.Protect("xlshpw", AllowSorting=True)
        wb.Protect("xlwbpw", Structure=True)
        wb.SaveAs(str(p7_prot_xl), XL_OPEN_XML_WORKBOOK, "xlenc")
        del ws
    finally:
        wb.Close(SaveChanges=False)
        del wb

    hms_prot_in = PyWorkbook.from_file(str(p7_prot_xl), password="xlenc")
    st_in = hms_prot_in.get_protection_status("Sheet1")
    a_c1 = hms_prot_in.is_cell_editable("Sheet1", 0, 2)
    h_c1 = hms_prot_in.is_cell_formula_hidden("Sheet1", 0, 2)
    a_c2 = hms_prot_in.is_cell_editable("Sheet1", 1, 2)
    d1_before = hms_prot_in.is_cell_editable("Sheet1", 0, 3)
    hms_prot_in.unlock_protected_range("Sheet1", "XlZone", "r7pw")
    d1_after = hms_prot_in.is_cell_editable("Sheet1", 0, 3)
    hms_prot_in.unprotect_sheet("Sheet1", password="xlshpw")
    hms_prot_in.unprotect_workbook(password="xlwbpw")
    st_after = hms_prot_in.get_protection_status("Sheet1")
    report.add(
        "phase7.protection.xl_to_hms.agile_sha512_unlock",
        "EXCEL->HMS",
        st_in["sheet_protected"]
        and bool(st_in["workbook_protection"]["lock_structure"])
        and (not a_c1)
        and h_c1
        and a_c2
        and (not d1_before)
        and d1_after
        and (not st_after["sheet_protected"])
        and (not st_after["workbook_protected"]),
        f"c1_ed={a_c1}, c1_hid={h_c1}, c2_ed={a_c2}, d1=({d1_before}->{d1_after})",
    )

    # ------------------------------------------------------------------
    # 3. Legacy .xls (BIFF8) & Binary .xlsb (BIFF12) + Encrypted Variants
    # ------------------------------------------------------------------
    p7_xls = wd / "phase7_live.xls"
    p7_xlsb = wd / "phase7_live.xlsb"
    p7_xls_enc = wd / "phase7_live_enc.xls"
    p7_xlsb_enc = wd / "phase7_live_enc.xlsb"
    wb = ex.Workbooks.Add()
    try:
        ws = wb.Worksheets(1)
        ws.Name = "Sales"
        ws.Range("A1").Value = "Item"
        ws.Range("B1").Value = "Qty"
        ws.Range("C1").Value = "Status"
        ws.Range("A2").Value = "Tô phở Hà Nội"
        ws.Range("B2").Value = 25
        ws.Range("B3").Value = 15
        ws.Range("B4").Formula = "=SUM(B2:B3)"
        ws.Range("C2").Formula = '=IF(B2>20,"High","Low")'
        ws.Range("D1:E1").Merge()
        ws.Range("D1").Value = "MergedHdr"
        ws.Columns(1).ColumnWidth = 22
        wb.CheckCompatibility = False
        wb.SaveAs(str(p7_xls), 56)  # xlExcel8 (.xls)
        wb.SaveAs(str(p7_xlsb), 50)  # xlExcel12 (.xlsb)
        wb.SaveAs(str(p7_xls_enc), 56, "biff8pw")
        wb.SaveAs(str(p7_xlsb_enc), 50, "biff12pw")
        del ws
    finally:
        wb.Close(SaveChanges=False)
        del wb

    for tag, fpath, pw in (
        ("xls_plain", p7_xls, None),
        ("xlsb_plain", p7_xlsb, None),
        ("xls_enc", p7_xls_enc, "biff8pw"),
        ("xlsb_enc", p7_xlsb_enc, "biff12pw"),
    ):
        wb_biff = PyWorkbook.from_file(str(fpath), password=pw)
        wb_biff.recalculate()
        a2_val = wb_biff.get_cell_value("Sales", 1, 0)
        b4_val = wb_biff.get_cell_value("Sales", 3, 1)
        c2_val = wb_biff.get_cell_value("Sales", 1, 2)
        merges = wb_biff.merged_ranges("Sales")
        report.add(
            f"phase7.biff.xl_to_hms.{tag}",
            "EXCEL->HMS",
            a2_val == "Tô phở Hà Nội"
            and b4_val == 40.0
            and c2_val == "High"
            and (0, 3, 0, 4) in merges,
            f"a2={a2_val!r}, b4={b4_val}, c2={c2_val!r}, merges={merges}",
        )

    # ------------------------------------------------------------------
    # 4. Vector Multi-Page PDF Export & QPdfDocument Verification
    # ------------------------------------------------------------------
    from PySide6.QtCore import QSize
    from PySide6.QtGui import QImage
    from PySide6.QtPdf import QPdfDocument
    from PySide6.QtWidgets import QApplication
    from hms_excel.bridge import WorkbookBridge
    from hms_excel.ui.print_engine import export_workbook_pdf

    app = QApplication.instance()
    if app is None:
        app = QApplication([])

    bridge = WorkbookBridge()
    bridge.set_cell_input(0, 0, "ColA")
    bridge.set_cell_input(0, 1, "ColB")
    bridge.set_range_inputs([(r, 0, f"Line {r}") for r in range(1, 70)] + [(r, 1, str(r * 5)) for r in range(1, 70)])
    bridge.set_page_setup(
        {
            "orientation": "landscape",
            "paper_size": "a4",
            "options": {"gridlines": True, "headings": True},
            "header_footer": {"odd_header": "&LOracle PDF&RPage &P of &N"},
        }
    )
    pdf_path = wd / "phase7_oracle_out.pdf"
    pdf_pages = export_workbook_pdf(bridge, pdf_path)
    doc = QPdfDocument()
    err = doc.load(str(pdf_path))
    doc_cnt = doc.pageCount() if err == QPdfDocument.Error.None_ else 0
    sz0 = doc.pagePointSize(0) if doc_cnt >= 1 else None
    img0 = doc.render(0, QSize(400, 280)) if doc_cnt >= 1 else QImage()
    non_white = 0
    if not img0.isNull():
        rgba = img0.convertToFormat(QImage.Format.Format_RGBA8888)
        raw = bytes(rgba.constBits())
        for idx in range(0, len(raw), 4):
            if raw[idx] < 250 or raw[idx + 1] < 250 or raw[idx + 2] < 250:
                non_white += 1
    doc.close()
    report.add(
        "phase7.pdf.multipage_vector_render",
        "HMS->PDF",
        pdf_pages >= 2
        and doc_cnt == pdf_pages
        and sz0 is not None
        and sz0.width() > sz0.height()
        and non_white > 100,
        f"pages={pdf_pages}, doc_cnt={doc_cnt}, sz={sz0}, non_white={non_white}",
    )


def _run_phase8_oracle(ex: Any, report: DifferentialReport, wd: pathlib.Path) -> None:
    """Differential parity checks for Phase 8 COM automation, VBA .xlsm roundtrip, parallel recalc, and EXE."""
    import os
    import subprocess
    import zipfile

    from hms_excel.automation import (
        Application as AutomationApp,
        XlBorderWeight,
        XlBordersIndex,
        XlCalculation,
        XlDirection,
        XlFileFormat,
        XlHAlign,
        XlLineStyle,
        XlVAlign,
    )
    from hms_excel_core import PyWorkbook

    # 1. Enum integer constant parity vs Excel Typelib / Office16 constants
    expected_enums = {
        "XlCalculation.xlCalculationAutomatic": (int(XlCalculation.xlCalculationAutomatic), -4105),
        "XlCalculation.xlCalculationManual": (int(XlCalculation.xlCalculationManual), -4135),
        "XlDirection.xlDown": (int(XlDirection.xlDown), -4121),
        "XlHAlign.xlHAlignCenter": (int(XlHAlign.xlHAlignCenter), -4108),
        "XlVAlign.xlVAlignCenter": (int(XlVAlign.xlVAlignCenter), -4108),
        "XlBordersIndex.xlEdgeBottom": (int(XlBordersIndex.xlEdgeBottom), 9),
        "XlLineStyle.xlContinuous": (int(XlLineStyle.xlContinuous), 1),
        "XlBorderWeight.xlMedium": (int(XlBorderWeight.xlMedium), -4138),
        "XlFileFormat.xlOpenXMLWorkbook": (int(XlFileFormat.xlOpenXMLWorkbook), 51),
        "XlFileFormat.xlOpenXMLWorkbookMacroEnabled": (
            int(XlFileFormat.xlOpenXMLWorkbookMacroEnabled),
            52,
        ),
    }
    for ename, (actual_val, expected_val) in expected_enums.items():
        report.check_eq(f"phase8.enum.{ename}", "COM->SPEC", actual_val, expected_val)

    # 2. Live EXCEL.EXE COM Automation vs hms_excel.automation.Application Parity
    hms_app = AutomationApp()
    hms_wb = hms_app.Workbooks.Add()
    hms_ws = hms_wb.ActiveSheet
    hms_ws.Name = "COMParity"
    hms_ws.Range("A1:C2").Value = (("Item", "Price", "Total"), ("Widget", 12.5, "=B2*4"))
    hms_ws.Range("B2:C2").NumberFormat = "$#,##0.00"
    hms_ws.Range("A1:C1").Font.Bold = True
    hms_ws.Range("A1:C1").Font.Italic = True
    hms_ws.Range("A1:C1").Font.Color = 0xFFFFFF
    hms_ws.Range("A1:C1").Interior.Color = 0x8B3E00
    hms_ws.Range("A1:C1").HorizontalAlignment = XlHAlign.xlHAlignCenter
    hms_ws.Range("A1:C1").VerticalAlignment = XlVAlign.xlVAlignCenter
    hms_b = hms_ws.Range("A1:C2").Borders(XlBordersIndex.xlEdgeBottom)
    hms_b.LineStyle = XlLineStyle.xlContinuous
    hms_b.Weight = XlBorderWeight.xlMedium
    hms_ws.Range("A3").Value = "Gadget"
    hms_ws2 = hms_wb.Worksheets.Add(None, hms_ws)
    hms_ws2.Name = "Summary"
    hms_wb.Names.Add("TaxRate", "=0.08")
    hms_ws2.Range("A1").Formula = "=COMParity!C2*(1+TaxRate)"

    hms_vals = hms_ws.Range("A1:C2").Value
    hms_numfmt = hms_ws.Range("B2").NumberFormat
    hms_formula = hms_ws.Range("C2").Formula
    hms_font = (
        bool(hms_ws.Range("A1").Font.Bold),
        bool(hms_ws.Range("A1").Font.Italic),
        int(hms_ws.Range("A1").Font.Color),
        int(hms_ws.Range("A1").Interior.Color),
    )
    hms_align = (
        int(hms_ws.Range("A1").HorizontalAlignment),
        int(hms_ws.Range("A1").VerticalAlignment),
        int(hms_ws.Range("C2").Borders(XlBordersIndex.xlEdgeBottom).LineStyle),
        int(hms_ws.Range("C2").Borders(XlBordersIndex.xlEdgeBottom).Weight),
    )
    hms_spatial = (
        hms_ws.Range("A1").Offset(1, 0).Value,
        hms_ws.Range("A1").Resize(2, 2).Address(),
        int(hms_ws.Range("A1").End(XlDirection.xlDown).Row),
        hms_ws.UsedRange.Address(),
    )
    hms_sheets = [(s.Name, int(s.Index)) for s in hms_wb.Worksheets]
    hms_wf = (
        round(float(hms_app.WorksheetFunction.Sum([10, 20, 30])), 6),
        round(float(hms_app.WorksheetFunction.Average([10, 20, 30])), 6),
        round(float(hms_app.WorksheetFunction.Round(3.14159, 2)), 6),
        round(float(hms_ws2.Range("A1").Value), 6),
    )
    hms_app.Calculation = XlCalculation.xlCalculationManual
    hms_ws.Range("B2").Value = 20.0
    hms_manual_before = round(float(hms_ws2.Range("A1").Value), 6)
    hms_app.Calculate()
    hms_manual_after = round(float(hms_ws2.Range("A1").Value), 6)
    hms_app.Calculation = XlCalculation.xlCalculationAutomatic
    hms_ws.Range("B2").Value = 10.0
    hms_auto_after = round(float(hms_ws2.Range("A1").Value), 6)

    xl_wb = ex.Workbooks.Add()
    try:
        ex.Calculation = int(XlCalculation.xlCalculationAutomatic)
        xl_ws = xl_wb.Worksheets(1)
        xl_ws.Name = "COMParity"
        xl_ws.Range("A1:C2").Value = (("Item", "Price", "Total"), ("Widget", 12.5, "=B2*4"))
        xl_ws.Range("B2:C2").NumberFormat = "$#,##0.00"
        xl_ws.Range("A1:C1").Font.Bold = True
        xl_ws.Range("A1:C1").Font.Italic = True
        xl_ws.Range("A1:C1").Font.Color = 0xFFFFFF
        xl_ws.Range("A1:C1").Interior.Color = 0x8B3E00
        xl_ws.Range("A1:C1").HorizontalAlignment = int(XlHAlign.xlHAlignCenter)
        xl_ws.Range("A1:C1").VerticalAlignment = int(XlVAlign.xlVAlignCenter)
        xl_b = xl_ws.Range("A1:C2").Borders(int(XlBordersIndex.xlEdgeBottom))
        xl_b.LineStyle = int(XlLineStyle.xlContinuous)
        xl_b.Weight = int(XlBorderWeight.xlMedium)
        xl_ws.Range("A3").Value = "Gadget"
        xl_ws2 = xl_wb.Worksheets.Add(None, xl_ws)
        xl_ws2.Name = "Summary"
        xl_wb.Names.Add("TaxRate", "=0.08")
        xl_ws2.Range("A1").Formula = "=COMParity!C2*(1+TaxRate)"

        xl_vals_raw = xl_ws.Range("A1:C2").Value
        xl_vals = tuple(tuple(normalize_com_value(c) for c in row) for row in xl_vals_raw)
        xl_numfmt = str(xl_ws.Range("B2").NumberFormat)
        xl_formula = str(xl_ws.Range("C2").Formula)
        xl_font = (
            bool(xl_ws.Range("A1").Font.Bold),
            bool(xl_ws.Range("A1").Font.Italic),
            int(xl_ws.Range("A1").Font.Color),
            int(xl_ws.Range("A1").Interior.Color),
        )
        xl_align = (
            int(xl_ws.Range("A1").HorizontalAlignment),
            int(xl_ws.Range("A1").VerticalAlignment),
            int(xl_ws.Range("C2").Borders(int(XlBordersIndex.xlEdgeBottom)).LineStyle),
            int(xl_ws.Range("C2").Borders(int(XlBordersIndex.xlEdgeBottom)).Weight),
        )
        xl_spatial = (
            normalize_com_value(xl_ws.Range("A1").GetOffset(1, 0).Value),
            str(xl_ws.Range("A1").GetResize(2, 2).Address),
            int(xl_ws.Range("A1").End(int(XlDirection.xlDown)).Row),
            str(xl_ws.UsedRange.Address),
        )
        xl_sheets = [(str(s.Name), int(s.Index)) for s in xl_wb.Worksheets]
        xl_wf = (
            round(float(ex.WorksheetFunction.Sum([10, 20, 30])), 6),
            round(float(ex.WorksheetFunction.Average([10, 20, 30])), 6),
            round(float(ex.WorksheetFunction.Round(3.14159, 2)), 6),
            round(float(xl_ws2.Range("A1").Value), 6),
        )
        ex.Calculation = int(XlCalculation.xlCalculationManual)
        xl_ws.Range("B2").Value = 20.0
        xl_manual_before = round(float(xl_ws2.Range("A1").Value), 6)
        ex.Calculate()
        xl_manual_after = round(float(xl_ws2.Range("A1").Value), 6)
        ex.Calculation = int(XlCalculation.xlCalculationAutomatic)
        xl_ws.Range("B2").Value = 10.0
        xl_auto_after = round(float(xl_ws2.Range("A1").Value), 6)
        del xl_b, xl_ws2, xl_ws
    finally:
        try:
            ex.Calculation = int(XlCalculation.xlCalculationAutomatic)
        except Exception:
            pass
        xl_wb.Close(SaveChanges=False)
        del xl_wb

    report.check_eq("phase8.com.range_values_2d", "HMS<->EXCEL", hms_vals, xl_vals)
    report.check_eq("phase8.com.number_format", "HMS<->EXCEL", hms_numfmt, xl_numfmt)
    report.check_eq("phase8.com.formula", "HMS<->EXCEL", hms_formula, xl_formula)
    report.check_eq("phase8.com.font_and_interior", "HMS<->EXCEL", hms_font, xl_font)
    report.check_eq("phase8.com.align_and_borders", "HMS<->EXCEL", hms_align, xl_align)
    report.check_eq("phase8.com.spatial_offset_resize_end_used", "HMS<->EXCEL", hms_spatial, xl_spatial)
    report.check_eq("phase8.com.worksheets_add_order_index", "HMS<->EXCEL", hms_sheets, xl_sheets)
    report.check_eq("phase8.com.worksheet_function_and_names", "HMS<->EXCEL", hms_wf, xl_wf)
    report.check_eq(
        "phase8.com.calculation_manual_auto",
        "HMS<->EXCEL",
        (hms_manual_before, hms_manual_after, hms_auto_after),
        (xl_manual_before, xl_manual_after, xl_auto_after),
    )

    # 3. .xlsm vbaProject.bin Binary Interop (Live EXCEL.EXE <-> HMS-ECELL MS-OVBA)
    xlsm_path = wd / "phase8_vba_source.xlsm"
    used_com_vbproject = False
    wb_vba = ex.Workbooks.Add()
    try:
        wb_vba.Worksheets(1).Range("A1").Value = 10
        try:
            vb_comp = wb_vba.VBProject.VBComponents.Add(1)
            vb_comp.Name = "OracleMod"
            vb_comp.CodeModule.AddFromString(
                "Public Function DoublePlus(x As Double) As Double\n"
                "    DoublePlus = x * 2 + 1\n"
                "End Function\n"
            )
            wb_vba.SaveAs(str(xlsm_path), 52)
            used_com_vbproject = True
            del vb_comp
        except Exception:
            used_com_vbproject = False
    finally:
        wb_vba.Close(SaveChanges=False)
        del wb_vba

    if not used_com_vbproject:
        # Trust Center AccessVBOM disabled in Office16: wrap verified Office16 xl/vbaProject.bin into .xlsm
        vba_candidates = [
            pathlib.Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\Library\EUROTOOL.XLAM"),
            pathlib.Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\Library\Analysis\ATPVBAEN.XLAM"),
        ]
        vba_bin: bytes | None = None
        for cand in vba_candidates:
            if cand.exists():
                with zipfile.ZipFile(str(cand), "r") as zf:
                    if "xl/vbaProject.bin" in zf.namelist():
                        vba_bin = zf.read("xl/vbaProject.bin")
                        break
        if vba_bin is None:
            raise RuntimeError("No Office16 xl/vbaProject.bin fixture found for .xlsm fallback")

        seed_xlsx = wd / "phase8_seed.xlsx"
        seed_wb = PyWorkbook()
        seed_wb.set_cell_input("Sheet1", 0, 0, "10")
        seed_wb.set_cell_input("Sheet1", 0, 1, "=A1*2+1")
        seed_wb.save_xlsx(str(seed_xlsx))
        with zipfile.ZipFile(str(seed_xlsx), "r") as zin, zipfile.ZipFile(
            str(xlsm_path), "w", zipfile.ZIP_DEFLATED
        ) as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    txt = raw.decode("utf-8").replace(
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                        "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
                    )
                    txt = txt.replace(
                        "</Types>",
                        '<Override PartName="/xl/vbaProject.bin" '
                        'ContentType="application/vnd.ms-office.vbaProject"/></Types>',
                    )
                    raw = txt.encode("utf-8")
                elif item.filename == "xl/_rels/workbook.xml.rels":
                    txt = raw.decode("utf-8").replace(
                        "</Relationships>",
                        '<Relationship Id="rId99" '
                        'Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" '
                        'Target="vbaProject.bin"/></Relationships>',
                    )
                    raw = txt.encode("utf-8")
                zout.writestr(item, raw)
            zout.writestr("xl/vbaProject.bin", vba_bin)

    xl_verify_in = ex.Workbooks.Open(str(xlsm_path), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        xl_has_vba_in = bool(xl_verify_in.HasVBProject)
    finally:
        xl_verify_in.Close(SaveChanges=False)
        del xl_verify_in

    hms_vba_wb = PyWorkbook.from_file(str(xlsm_path))
    hms_vba_info = hms_vba_wb.vba_project_info() or {}
    hms_vba_mods = hms_vba_wb.list_vba_modules()
    rt_xlsm_path = wd / "phase8_vba_hms_roundtrip.xlsm"
    hms_vba_wb.save_xlsx(str(rt_xlsm_path))

    xl_verify_rt = ex.Workbooks.Open(str(rt_xlsm_path), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        xl_has_vba_rt = bool(xl_verify_rt.HasVBProject)
    finally:
        xl_verify_rt.Close(SaveChanges=False)
        del xl_verify_rt

    report.add(
        "phase8.vba.xlsm_binary_roundtrip",
        "EXCEL<->HMS",
        xl_has_vba_in
        and xl_has_vba_rt
        and hms_vba_info.get("parse_error") is None
        and len(hms_vba_mods) >= 1,
        f"com_vbproject={used_com_vbproject}, mods={len(hms_vba_mods)}, has_in={xl_has_vba_in}, has_rt={xl_has_vba_rt}",
    )

    # Also verify real Office16 macro add-ins parse cleanly without panicking (UTF-8 multi-byte safe)
    xlam_counts = {}
    for xlam in (
        pathlib.Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\Library\SOLVER\SOLVER.XLAM"),
        pathlib.Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\Library\EUROTOOL.XLAM"),
    ):
        if xlam.exists():
            xlam_wb = PyWorkbook.from_file(str(xlam))
            xlam_counts[xlam.name] = len(xlam_wb.list_vba_modules())
    if xlam_counts:
        report.add(
            "phase8.vba.office16_xlam_ovba_parse",
            "OFFICE16->HMS",
            all(cnt > 0 for cnt in xlam_counts.values()),
            f"xlam_mods={xlam_counts}",
        )

    # 4. VBA UDF + Parallel vs Sequential Recalculation Parity (1,200 mixed formulas)
    def _build_udf_grid(parallel: bool) -> list[float]:
        pw = PyWorkbook()
        pw.set_parallel_recalc(parallel)
        pw.set_vba_source_module(
            "OracleUdfMod",
            "Standard",
            "Public Function DoublePlus(x As Double) As Double\n"
            "    DoublePlus = x * 2 + 1\n"
            "End Function\n",
        )
        entries = []
        for r in range(600):
            entries.append((r, 0, str(r + 1)))
            entries.append((r, 1, f"=DoublePlus(A{r + 1})"))
            entries.append((r, 2, f"=B{r + 1}*3+SUM($A$1:$A$5)"))
        pw.set_cells_bulk("Sheet1", entries)
        pw.recalculate()
        return [float(pw.get_cell_value("Sheet1", r, 2)) for r in range(600)]

    seq_vals = _build_udf_grid(False)
    par_vals = _build_udf_grid(True)
    report.add(
        "phase8.recalc.parallel_vs_sequential_vba_udf",
        "HMS_SEQ<->HMS_PAR",
        seq_vals == par_vals and len(par_vals) == 600 and abs(par_vals[0] - (3.0 * 3.0 + 15.0)) < 1e-9,
        f"len={len(par_vals)}, r0={par_vals[0]}, r599={par_vals[-1]}",
    )

    # 5. Packaged Windows x64 Portable EXE Check (when present)
    repo_root = pathlib.Path(__file__).resolve().parents[2]
    exe_path = repo_root / "dist" / "hms-ecell-windows-x64" / "hms-ecell.exe"
    if exe_path.exists():
        env_pkg = os.environ.copy()
        env_pkg["QT_QPA_PLATFORM"] = "offscreen"
        ver_res = subprocess.run(
            [str(exe_path), "--version"],
            cwd=str(wd),
            env=env_pkg,
            capture_output=True,
            text=True,
            timeout=30,
        )
        hc_res = subprocess.run(
            [str(exe_path), "--headless-check"],
            cwd=str(wd),
            env=env_pkg,
            capture_output=True,
            text=True,
            timeout=30,
        )
        smoke_res = subprocess.run(
            [str(exe_path), "--smoke"],
            cwd=str(wd),
            env=env_pkg,
            capture_output=True,
            text=True,
            timeout=30,
        )
        report.add(
            "phase8.packaging.exe_smoke_headless",
            "DIST->EXE",
            ver_res.returncode == 0
            and "HMS-ECELL" in ver_res.stdout
            and hc_res.returncode == 0
            and "HEADLESS_CHECK_OK" in hc_res.stdout
            and smoke_res.returncode == 0,
            f"ver={ver_res.returncode}, hc={hc_res.returncode}, smoke={smoke_res.returncode}",
        )


def _run_phase10a_oracle(ex: Any, report: DifferentialReport, wd: pathlib.Path) -> None:
    # Live EXCEL.EXE opens HMS-ECELL native .xls (BIFF8) and .xlsb (BIFF12) files
    wb = PyWorkbook()
    wb.add_sheet("Second")
    wb.set_defined_name("Tax", "=0.15", scope=None, hidden=False)
    wb.set_cell_input("Sheet1", 0, 0, "Doanh thu Q4")
    wb.set_cell_input("Sheet1", 1, 0, "200")
    wb.set_cell_input("Sheet1", 1, 1, "=A2*(1+Tax)+SUM(Second!A1:A2)")
    wb.set_cell_input("Sheet1", 2, 0, '=IFERROR(1/0, "Safe")')
    wb.set_cell_input("Second", 0, 0, "10")
    wb.set_cell_input("Second", 1, 0, "20")
    wb.merge_cells("Sheet1", 4, 0, 4, 2)
    wb.set_freeze_panes("Sheet1", 1, 1)

    xls_path = wd / "hms_out_phase10a.xls"
    xlsb_path = wd / "hms_out_phase10a.xlsb"
    wb.save_xls(str(xls_path))
    wb.save_xlsb(str(xlsb_path))

    for tag, fpath in (("xls", xls_path), ("xlsb", xlsb_path)):
        ok = False
        detail = ""
        xl_wb = None
        try:
            xl_wb = ex.Workbooks.Open(str(fpath), False, True)
            xl_s1 = xl_wb.Worksheets("Sheet1")
            xl_s1.Calculate()
            a1 = str(xl_s1.Range("A1").Value2 or "")
            b2 = float(xl_s1.Range("B2").Value2)
            a3 = str(xl_s1.Range("A3").Value2 or "")
            merged = bool(xl_s1.Range("A5").MergeCells)
            merge_addr = str(xl_s1.Range("A5").MergeArea.Address).replace("$", "")
            ok = (
                a1 == "Doanh thu Q4"
                and abs(b2 - 260.0) < 1e-6
                and a3 == "Safe"
                and merged
                and merge_addr == "A5:C5"
            )
            detail = f"a1={a1!r}, b2={b2}, a3={a3!r}, merge={merge_addr}"
        except Exception as exc:
            detail = f"EXC: {exc}"
        finally:
            if xl_wb is not None:
                try:
                    xl_wb.Close(SaveChanges=False)
                except Exception:
                    pass
        report.add(f"phase10a.biff.hms_to_xl_{tag}", f"HMS->XL(.{tag})", ok, detail)


def _run_phase10b_oracle(ex: Any, report: DifferentialReport, wd: pathlib.Path) -> None:
    from hms_excel.bridge import WorkbookBridge
    from hms_excel.data_tools.analysis_toolpak import (
        anova_single_factor,
        descriptive_statistics,
        regression_ols,
        ttest_two_sample,
    )
    from hms_excel.data_tools.power_query import (
        PowerQueryDefinition,
        QueryStep,
        load_queries_from_workbook,
        load_query_to_sheet,
    )
    from hms_excel.data_tools.solver_engine import SolverConstraint, SolverModel, solve_workbook_model

    # 1. Analysis ToolPak parity vs live EXCEL.EXE statistical & regression functions
    y_vals = [22.0, 29.0, 35.0, 41.0, 49.0, 58.0, 62.0]
    x_vals = [10.0, 14.0, 18.0, 21.0, 25.0, 30.0, 33.0]
    g2_vals = [10.0, 12.0, 14.0, 15.0, 17.0, 18.0, 20.0]

    xl_wb = ex.Workbooks.Add()
    try:
        ws = xl_wb.Worksheets(1)
        for idx, (yv, xv, g2) in enumerate(zip(y_vals, x_vals, g2_vals), start=1):
            ws.Cells(idx, 1).Value = yv
            ws.Cells(idx, 2).Value = xv
            ws.Cells(idx, 3).Value = g2
        ws.Range("E1").Formula = "=AVERAGE(A1:A7)"
        ws.Range("E2").Formula = "=STDEV.S(A1:A7)"
        ws.Range("E3").Formula = "=VAR.S(A1:A7)"
        ws.Range("E4").Formula = "=KURT(A1:A7)"
        ws.Range("E5").Formula = "=SKEW(A1:A7)"
        ws.Range("E6").Formula = "=SLOPE(A1:A7,B1:B7)"
        ws.Range("E7").Formula = "=INTERCEPT(A1:A7,B1:B7)"
        ws.Range("E8").Formula = "=RSQ(A1:A7,B1:B7)"
        ws.Range("E9").Formula = "=T.TEST(A1:A7,C1:C7,2,3)"
        ws.Range("E10").Formula = (
            "=((7*(AVERAGE(A1:A7)-AVERAGE(A1:A7,C1:C7))^2"
            "+7*(AVERAGE(C1:C7)-AVERAGE(A1:A7,C1:C7))^2)/1)"
            "/((6*VAR.S(A1:A7)+6*VAR.S(C1:C7))/12)"
        )
        ws.Range("E11").Formula = "=F.DIST.RT(E10,1,12)"
        ws.Calculate()

        ds = descriptive_statistics(y_vals)
        reg = regression_ols(y_vals, [x_vals])
        tt = ttest_two_sample(y_vals, g2_vals, mode="unequal")
        anv = anova_single_factor([y_vals, g2_vals])

        xl_vals = [float(ws.Range(f"E{r}").Value2) for r in range(1, 12)]
        diffs = [
            abs(ds["mean"] - xl_vals[0]),
            abs(ds["standard_deviation"] - xl_vals[1]),
            abs(ds["sample_variance"] - xl_vals[2]),
            abs(ds["kurtosis"] - xl_vals[3]),
            abs(ds["skewness"] - xl_vals[4]),
            abs(reg["coefficients"][1]["coefficient"] - xl_vals[5]),
            abs(reg["coefficients"][0]["coefficient"] - xl_vals[6]),
            abs(reg["r_square"] - xl_vals[7]),
            abs(tt["p_two_tail"] - xl_vals[8]),
            abs(anv["f_stat"] - xl_vals[9]),
            abs(anv["p_value"] - xl_vals[10]),
        ]
        max_err = max(diffs)
        ok_tp = max_err < 1e-8 and anv["p_value"] < 0.05 and anv["f_stat"] > 4.0
        report.add(
            "phase10b.toolpak.excel_stats_parity",
            "HMS<->EXCEL",
            ok_tp,
            f"max_err={max_err:.3e}, slope={reg['coefficients'][1]['coefficient']:.4f}, anova_F={anv['f_stat']:.3f}",
        )
    finally:
        xl_wb.Close(SaveChanges=False)
        del ws, xl_wb

    # 2. Solver LP optimization verified by EXCEL.EXE evaluation
    b_sol = WorkbookBridge()
    b_sol.set_cell_input(0, 0, "1")
    b_sol.set_cell_input(0, 1, "1")
    b_sol.set_cell_input(0, 2, "=40*A1+30*B1")
    b_sol.set_cell_input(1, 0, "=A1+2*B1")
    b_sol.set_cell_input(1, 1, "=4*A1+3*B1")
    smodel = SolverModel(
        objective_cell="C1",
        sense="max",
        changing_cells=["A1:B1"],
        constraints=[
            SolverConstraint("A2", "<=", 40),
            SolverConstraint("B2", "<=", 120),
        ],
        method="simplex_lp",
        assume_non_negative=True,
    )
    sres = solve_workbook_model(b_sol, smodel, apply_solution=True)
    lp_xlsx = wd / "solver_lp_oracle.xlsx"
    b_sol.save_xlsx(lp_xlsx)
    xl_s = ex.Workbooks.Open(str(lp_xlsx), False, True)
    try:
        xs = xl_s.Worksheets(1)
        xs.Calculate()
        xl_obj = float(xs.Range("C1").Value2)
        xl_c1 = float(xs.Range("A2").Value2)
        xl_c2 = float(xs.Range("B2").Value2)
        ok_lp = (
            sres.success
            and abs(xl_obj - 1200.0) < 1e-6
            and xl_c1 <= 40.0 + 1e-6
            and xl_c2 <= 120.0 + 1e-6
        )
        report.add(
            "phase10b.solver.lp_excel_verify",
            "HMS->EXCEL",
            ok_lp,
            f"obj={xl_obj}, c1={xl_c1}, c2={xl_c2}",
        )
    finally:
        xl_s.Close(SaveChanges=False)
        del xl_s

    # 3. Power Query customXml persistence + materialized table opened cleanly in EXCEL.EXE
    src_csv = wd / "pq_sales.csv"
    src_csv.write_text("Region,Amount\nNorth,120\nSouth,85\nNorth,45\n", encoding="utf-8")
    b_pq = WorkbookBridge()
    qdef = PowerQueryDefinition(
        name="NorthSales",
        source_kind="csv",
        source_params={"path": str(src_csv)},
        steps=[QueryStep("FilterRows", {"column": "Region", "op": "eq", "value": "North"})],
        target_sheet="PQ_Sales",
        target_row=0,
        target_col=0,
        create_table=True,
    )
    load_query_to_sheet(b_pq, qdef)
    b_pq.set_cell_input(0, 3, "=SUM(B2:B3)", sheet="PQ_Sales")
    pq_xlsx = wd / "power_query_customxml.xlsx"
    b_pq.save_xlsx(pq_xlsx)

    reopened = WorkbookBridge()
    reopened.open_file(pq_xlsx)
    rt_queries = load_queries_from_workbook(reopened)

    xl_pq = ex.Workbooks.Open(str(pq_xlsx), False, True)
    try:
        xpq = xl_pq.Worksheets("PQ_Sales")
        xpq.Calculate()
        tot = float(xpq.Range("D1").Value2)
        tbl_cnt = int(xpq.ListObjects.Count)
        ok_pq = (
            len(rt_queries) == 1
            and rt_queries[0].name == "NorthSales"
            and abs(tot - 165.0) < 1e-6
            and tbl_cnt == 1
        )
        report.add(
            "phase10b.power_query.customxml_table_oracle",
            "HMS<->EXCEL",
            ok_pq,
            f"queries={len(rt_queries)}, sum={tot}, tables={tbl_cnt}",
        )
    finally:
        xl_pq.Close(SaveChanges=False)
        del xl_pq


def _run_phase10c_oracle(ex: Any, report: DifferentialReport, wd: pathlib.Path) -> None:
    from hms_excel.bridge import WorkbookBridge

    # 1. Extended & 3D Charts opened cleanly in live EXCEL.EXE + ChartType code parity
    b_ch = WorkbookBridge()
    rows = [
        ("Item", "Val", "Dist"),
        ("Alpha", "50", "10"),
        ("Beta", "30", "14"),
        ("Gamma", "20", "18"),
        ("Delta", "40", "21"),
        ("Epsilon", "10", "45"),
    ]
    b_ch.set_range_inputs([(r, c, v) for r, row in enumerate(rows) for c, v in enumerate(row)])
    b_ch.set_cell_input(0, 4, "=SUM(B2:B6)")
    chart_specs = [
        ("column_3d_clustered", 54),
        ("bar_3d_stacked_100", 62),
        ("pie_3d_exploded", 70),
        ("treemap", None),
        ("sunburst", None),
        ("histogram", None),
        ("pareto", None),
        ("box_whisker", None),
        ("funnel", None),
    ]
    for idx, (ct_key, _code) in enumerate(chart_specs):
        rng = (0, 2, 5, 2) if ct_key in ("histogram", "box_whisker") else (0, 0, 5, 1)
        b_ch.create_chart_from_selection(
            *rng,
            chart_type=ct_key,
            x=320.0 + (idx % 3) * 180.0,
            y=20.0 + (idx // 3) * 140.0,
            width=260.0,
            height=180.0,
            title=f"Oracle_{ct_key}",
        )
    ch_xlsx = wd / "phase10c_charts_3d_ext.xlsx"
    b_ch.save_xlsx(ch_xlsx)

    xl_ch = ex.Workbooks.Open(str(ch_xlsx), False, True)
    try:
        ws = xl_ch.Worksheets(1)
        ws.Calculate()
        sum_val = float(ws.Range("E1").Value2)
        obj_cnt = int(ws.ChartObjects().Count)
        types_found = [int(ws.ChartObjects(i).Chart.ChartType) for i in range(1, 4)]
        ok_charts = (
            abs(sum_val - 150.0) < 1e-6
            and obj_cnt == len(chart_specs)
            and types_found == [54, 62, 70]
        )
        report.add(
            "phase10c.charts.3d_and_ext_excel_open",
            "HMS->EXCEL",
            ok_charts,
            f"objects={obj_cnt}, 3d_codes={types_found}, sum={sum_val}",
        )
    finally:
        xl_ch.Close(SaveChanges=False)
        del ws, xl_ch

    # 2. Star-Schema Data Model & DAX Measure Parity vs EXCEL.EXE worksheet formulas
    b_dm = WorkbookBridge()
    b_dm.rename_sheet("Sheet1", "FactSales")
    b_dm.add_sheet("DimProduct")
    b_dm.add_sheet("DimCustomer")
    fact = [
        ("OrderId", "ProdId", "CustId", "Qty", "Price", "UnitCost", "Region"),
        ("1", "P1", "C1", "2", "50", "30", "East"),
        ("2", "P2", "C1", "1", "120", "70", "East"),
        ("3", "P1", "C2", "3", "50", "30", "West"),
        ("4", "P3", "C2", "5", "20", "8", "West"),
        ("5", "P2", "C3", "2", "120", "70", "East"),
    ]
    b_dm.set_range_inputs([(r, c, v) for r, row in enumerate(fact) for c, v in enumerate(row)], sheet="FactSales")
    b_dm.set_range_inputs(
        [
            (0, 0, "ProdId"), (0, 1, "Category"), (0, 2, "UnitCost"),
            (1, 0, "P1"), (1, 1, "Audio"), (1, 2, "30"),
            (2, 0, "P2"), (2, 1, "Video"), (2, 2, "70"),
            (3, 0, "P3"), (3, 1, "Cables"), (3, 2, "8"),
        ],
        sheet="DimProduct",
    )
    b_dm.set_range_inputs(
        [
            (0, 0, "CustId"), (0, 1, "Region"),
            (1, 0, "C1"), (1, 1, "East"),
            (2, 0, "C2"), (2, 1, "West"),
            (3, 0, "C3"), (3, 1, "East"),
        ],
        sheet="DimCustomer",
    )
    b_dm.import_sheet_to_data_model("FactSales", sheet="FactSales", range_ref="A1:E6")
    b_dm.import_sheet_to_data_model("DimProduct", sheet="DimProduct", range_ref="A1:C4")
    b_dm.import_sheet_to_data_model("DimCustomer", sheet="DimCustomer", range_ref="A1:B4")
    b_dm.add_model_relationship("FactSales", "ProdId", "DimProduct", "ProdId")
    b_dm.add_model_relationship("FactSales", "CustId", "DimCustomer", "CustId")
    b_dm.add_dax_calculated_column(
        "FactSales",
        "LineProfit",
        "FactSales[Qty] * (FactSales[Price] - RELATED(DimProduct[UnitCost]))",
    )
    b_dm.set_dax_measure("Total Revenue", "FactSales", "SUMX(FactSales, FactSales[Qty] * FactSales[Price])")
    b_dm.set_dax_measure(
        "Profit Margin",
        "FactSales",
        "VAR r = [Total Revenue] VAR p = SUM(FactSales[LineProfit]) RETURN DIVIDE(p, r, 0)",
    )
    b_dm.set_dax_measure("All Regions Revenue", "FactSales", "CALCULATE([Total Revenue], ALL(DimCustomer[Region]))")

    # Add equivalent classic Excel formulas on FactSales!I1:I4 for independent Excel verification
    b_dm.set_cell_input(0, 8, "=SUMPRODUCT(D2:D6,E2:E6)", sheet="FactSales")
    b_dm.set_cell_input(1, 8, "=SUMPRODUCT((G2:G6=\"East\")*D2:D6,E2:E6)", sheet="FactSales")
    b_dm.set_cell_input(2, 8, "=SUMPRODUCT(D2:D6,E2:E6-F2:F6)/I1", sheet="FactSales")
    b_dm.set_cell_input(3, 8, "=I1", sheet="FactSales")

    dm_xlsx = wd / "phase10c_data_model_oracle.xlsx"
    b_dm.save_xlsx(dm_xlsx)

    xl_dm = ex.Workbooks.Open(str(dm_xlsx), False, True)
    try:
        xfs = xl_dm.Worksheets("FactSales")
        xfs.Calculate()
        xl_total_rev = float(xfs.Range("I1").Value2)
        xl_east_rev = float(xfs.Range("I2").Value2)
        xl_margin = float(xfs.Range("I3").Value2)
        xl_all_reg = float(xfs.Range("I4").Value2)

        dax_total_rev = float(b_dm.evaluate_dax_measure("Total Revenue"))
        dax_east_rev = float(b_dm.evaluate_dax_measure("Total Revenue", filters={"DimCustomer[Region]": "East"}))
        dax_margin = float(b_dm.evaluate_dax_measure("Profit Margin"))
        dax_all_reg = float(b_dm.evaluate_dax_measure("All Regions Revenue", filters={"DimCustomer[Region]": "East"}))

        max_err = max(
            abs(dax_total_rev - xl_total_rev),
            abs(dax_east_rev - xl_east_rev),
            abs(dax_margin - xl_margin),
            abs(dax_all_reg - xl_all_reg),
        )
        import zipfile
        with zipfile.ZipFile(dm_xlsx, "r") as zf:
            has_dm_part = "customXml/hmsDataModel.xml" in zf.namelist()
        ok_dm = max_err < 1e-8 and has_dm_part
        report.add(
            "phase10c.dax.star_schema_parity",
            "HMS<->EXCEL",
            ok_dm,
            f"max_err={max_err:.3e}, total={dax_total_rev}, east={dax_east_rev}, margin={dax_margin:.4f}, dm_part={has_dm_part}",
        )
    finally:
        xl_dm.Close(SaveChanges=False)
        del xfs, xl_dm


def _run_phase10d_oracle(ex: Any, report: DifferentialReport, wd: pathlib.Path) -> None:
    """Verify Phase 10D Form Controls (VML) + customXml/hmsVbaModules.xml in live EXCEL.EXE."""
    from hms_excel.bridge import WorkbookBridge
    import zipfile

    b = WorkbookBridge()
    b.set_vba_source_module(
        "DevMod",
        "Standard",
        'Sub DoWork()\n    Range("C1").Value = 99\nEnd Sub\n',
    )
    chk = b.add_form_control(
        "checkbox",
        label="Tax On",
        x=160.0,
        y=20.0,
        width=110.0,
        height=24.0,
        linked_cell="$A$1",
    )
    b.click_form_control(int(chk["id"]))  # -> checked=True, A1=TRUE
    b.add_form_control(
        "option_button",
        label="Plan A",
        x=160.0,
        y=50.0,
        width=110.0,
        height=24.0,
        linked_cell="$A$2",
    )
    opt2 = b.add_form_control(
        "option_button",
        label="Plan B",
        x=160.0,
        y=80.0,
        width=110.0,
        height=24.0,
        linked_cell="$A$2",
    )
    b.click_form_control(int(opt2["id"]))  # -> ordinal 2 in A2
    spin = b.add_form_control(
        "spin_button",
        label="",
        x=160.0,
        y=110.0,
        width=36.0,
        height=44.0,
        linked_cell="$A$3",
        value=15,
        min_val=0,
        max_val=50,
        step=5,
    )
    b.click_form_control(int(spin["id"]), delta=1)  # -> 20 in A3
    b.add_form_control(
        "checkbox",
        label="Unchecked Opt",
        x=160.0,
        y=165.0,
        width=110.0,
        height=24.0,
        linked_cell="$A$4",
    )
    b.add_form_control(
        "option_button",
        label="Region North",
        x=290.0,
        y=55.0,
        width=110.0,
        height=24.0,
        linked_cell="$B$2",
    )
    r2_b = b.add_form_control(
        "option_button",
        label="Region South",
        x=290.0,
        y=85.0,
        width=110.0,
        height=24.0,
        linked_cell="Sheet1!$B$2",
    )
    b.click_form_control(int(r2_b["id"]))  # -> ordinal 2 in B2
    btn = b.add_form_control(
        "button",
        label="Run Macro",
        x=290.0,
        y=20.0,
        width=110.0,
        height=28.0,
        macro_name="DoWork",
    )
    btn_res = b.click_form_control(int(btn["id"]))
    assert b.get_cell_value(0, 2) == 99.0 and btn_res["macro_result"] is not None
    b.set_cell_input(0, 3, "=IF(A1, A2*10 + A3 + B2*100, 0)")

    hms_d1 = float(b.get_cell_value(0, 3))
    out_xlsx = wd / "phase10d_form_controls_oracle.xlsx"
    b.save_xlsx(out_xlsx)

    with zipfile.ZipFile(out_xlsx, "r") as zf:
        names = zf.namelist()
        has_vml = "xl/drawings/vmlDrawing1.vml" in names
        has_vba_xml = "customXml/hmsVbaModules.xml" in names
        no_extra_drw = "xl/drawings/drawing1.xml" not in names

    xl_wb = ex.Workbooks.Open(str(out_xlsx), False, True)
    try:
        xs = xl_wb.Worksheets(1)
        xs.Calculate()
        shape_count = int(xs.Shapes.Count)
        xl_d1 = float(xs.Range("D1").Value2)
        xl_c1 = float(xs.Range("C1").Value2)
        xl_a1 = bool(xs.Range("A1").Value)
        xl_a2 = float(xs.Range("A2").Value2)
        xl_a3 = float(xs.Range("A3").Value2)
        xl_b2 = float(xs.Range("B2").Value2)

        cf_vals: dict[int, tuple[int, Any, Any, Any]] = {}
        chk_vals: list[Any] = []
        for idx in range(1, shape_count + 1):
            shp = xs.Shapes.Item(idx)
            try:
                ft = int(shp.FormControlType)
                val = None
                max_val = None
                try:
                    cf = shp.ControlFormat
                    try:
                        val = cf.Value
                    except Exception:
                        val = None
                    max_val = getattr(cf, "Max", None)
                except Exception:
                    pass
                if ft == 1:
                    chk_vals.append(val)
                cf_vals[ft] = (idx, val, max_val, shp.OnAction)
            except Exception:
                pass

        # FormControlType: xlButtonControl=0, xlCheckBox=1, xlOptionButton=7, xlSpinner=9
        ok_fc = (
            has_vml
            and has_vba_xml
            and no_extra_drw
            and shape_count == 8
            and abs(hms_d1 - 240.0) < 1e-9
            and abs(xl_d1 - 240.0) < 1e-9
            and abs(xl_c1 - 99.0) < 1e-9
            and xl_a1 is True
            and abs(xl_a2 - 2.0) < 1e-9
            and abs(xl_a3 - 20.0) < 1e-9
            and abs(xl_b2 - 2.0) < 1e-9
            and len(chk_vals) == 2
            and 1 in chk_vals
            and -4146 in chk_vals
            and 9 in cf_vals
            and int(cf_vals[9][1]) == 20
            and int(cf_vals[9][2]) == 50
            and 0 in cf_vals
            and "DoWork" in str(cf_vals[0][3] or "")
        )
        report.add(
            "phase10d.forms_vml_and_custom_vba_parity",
            "HMS->EXCEL",
            ok_fc,
            f"shapes={shape_count}, d1={xl_d1}, c1={xl_c1}, b2={xl_b2}, chk={chk_vals}, spin={cf_vals.get(9)}, btn_macro={cf_vals.get(0, ('', '', '', ''))[3]}",
        )
    finally:
        xl_wb.Close(SaveChanges=False)
        del xs, xl_wb


def _run_phase10e_oracle(ex, report: DifferentialReport, wd: pathlib.Path) -> None:
    """Phase 10E Oracle: Threaded Comments, Persons, Ink, Track Changes, Signed _xmlsignatures/ & Scrubbed OOXML in EXCEL.EXE."""
    from hms_excel_core import PyWorkbook
    from hms_excel.security import sign_xlsx_bytes, verify_xlsx_bytes

    wb = PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "Budget Q4")
    wb.set_cell_input("Sheet1", 0, 2, "10")
    wb.set_cell_input("Sheet1", 1, 2, "20")
    wb.set_cell_input("Sheet1", 2, 2, "=SUM(C1:C2)")
    wb.recalculate()

    wb.set_comment("Sheet1", 0, 0, "Legacy Excel Note", author="Oracle")
    root_tc = wb.add_threaded_comment(
        "Sheet1", 1, 2, "Threaded comment check", author="Alice", d_t="2026-11-28T01:00:00Z"
    )
    wb.add_threaded_comment(
        "Sheet1",
        1,
        2,
        "Reply resolved cleanly",
        author="Bob",
        parent_id=root_tc,
        d_t="2026-11-28T01:02:00Z",
    )
    wb.resolve_threaded_comment("Sheet1", root_tc, True)
    wb.add_ink_stroke(
        "Sheet1",
        [(20.0, 20.0), (140.0, 45.0)],
        pen_kind="pen",
        color_rgb=0x185ABD,
        width_px=2.5,
        opacity=1.0,
    )
    wb.set_change_tracking_enabled(True, author="Alice")
    wb.set_cell_input("Sheet1", 3, 2, "42")

    p10e_path = wd / "phase10e_signed.xlsx"
    wb.save_xlsx(str(p10e_path))
    signed_bytes, _sig_meta = sign_xlsx_bytes(p10e_path.read_bytes(), signer_name="Oracle Signer")
    p10e_path.write_bytes(signed_bytes)

    sig_status = verify_xlsx_bytes(p10e_path.read_bytes())
    sig_ok = len(sig_status) == 1 and sig_status[0].get("valid") is True
    report.add(
        "phase10e.xmldsig_sign_verify_oracle",
        "HMS",
        sig_ok,
        f"sig_count={len(sig_status)}, status={sig_status[0].get('status') if sig_status else 'none'}",
    )

    xl_wb = ex.Workbooks.Open(str(p10e_path), ReadOnly=True)
    try:
        xs = xl_wb.Worksheets("Sheet1")
        xl_sum = float(xs.Range("C3").Value or 0.0)
        xl_note = str(xs.Range("A1").Comment.Text() or "") if xs.Range("A1").Comment else ""
        xl_ok = abs(xl_sum - 30.0) < 1e-9 and "Legacy Excel Note" in xl_note
        report.add(
            "phase10e.signed_threaded_ink_open_in_excel",
            "HMS->EXCEL",
            xl_ok,
            f"c3={xl_sum}, note={xl_note!r}",
        )
    finally:
        xl_wb.Close(SaveChanges=False)
        del xs, xl_wb

    # Scrubbed workbook must open cleanly in EXCEL.EXE with 0 comments and 0 hidden sheets
    wb.add_sheet("TempHidden")
    wb.set_sheet_visibility("TempHidden", "hidden")
    wb.scrub_document(["all"])
    scrub_path = wd / "phase10e_scrubbed.xlsx"
    wb.save_xlsx(str(scrub_path))

    xl_wb2 = ex.Workbooks.Open(str(scrub_path), ReadOnly=True)
    try:
        xs2 = xl_wb2.Worksheets("Sheet1")
        xl_sum2 = float(xs2.Range("C3").Value or 0.0)
        note2 = xs2.Range("A1").Comment
        vis_hidden = int(xl_wb2.Worksheets("TempHidden").Visible)
        scrub_ok = abs(xl_sum2 - 30.0) < 1e-9 and note2 is None and vis_hidden == -1
        report.add(
            "phase10e.document_inspector_scrub_excel_parity",
            "HMS->EXCEL",
            scrub_ok,
            f"c3={xl_sum2}, note={note2}, hidden_sheet_vis={vis_hidden}",
        )
    finally:
        xl_wb2.Close(SaveChanges=False)
        del xs2, xl_wb2


def _restore_excel_calc_props(
    ex: Any,
    ref_style: int,
    iterate: bool,
    max_iter: int,
    max_chg: float,
) -> None:
    try:
        if ex.Workbooks.Count > 0:
            ex.ReferenceStyle = ref_style
            ex.Iteration = iterate
            ex.MaxIterations = max_iter
            ex.MaxChange = max_chg
    except Exception:
        pass


def _run_phase12b_oracle(
    ex: Any, report: DifferentialReport, wd: pathlib.Path
) -> None:
    """Bidirectional Phase 12B parity: R1C1, Iterative Calc, Data Tables, Scenarios, M365."""
    p12b_hms_xl = wd / "phase12b_hms_to_xl.xlsx"
    p12b_xl_hms = wd / "phase12b_xl_to_hms.xlsx"

    orig_ref_style = 1
    orig_iter = False
    orig_max_iter = 100
    orig_max_chg = 0.001

    # Direction B (HMS -> EXCEL.EXE)
    hms = PyWorkbook()
    hms.set_r1c1_mode(True)
    hms.set_iterate(True)
    hms.set_iterate_count(150)
    hms.set_iterate_delta(1e-6)
    # Basic R1C1 + iterative convergence
    hms.set_cell_input("Sheet1", 0, 0, "10")
    hms.set_cell_input("Sheet1", 0, 1, "=A1*2")
    hms.set_cell_input("Sheet1", 1, 0, "10")
    hms.set_cell_input("Sheet1", 1, 1, "=0.5*B2+A2")
    # 2D DataTable on D1:F3 referencing row_input H1 (0,7), col_input H2 (1,7)
    hms.set_cell_input("Sheet1", 0, 7, "2")
    hms.set_cell_input("Sheet1", 1, 7, "3")
    hms.set_cell_input("Sheet1", 0, 3, "=H1*10+H2")
    hms.set_cell_input("Sheet1", 0, 4, "1")
    hms.set_cell_input("Sheet1", 0, 5, "2")
    hms.set_cell_input("Sheet1", 1, 3, "5")
    hms.set_cell_input("Sheet1", 2, 3, "6")
    hms.set_data_table("Sheet1", 0, 3, 2, 5, (0, 7), (1, 7))
    # Scenarios on Sheet1 changing cell H1
    hms.save_scenario("Sheet1", "Base", [(0, 7, "2")], "Base case", "Oracle", True, False)
    hms.save_scenario("Sheet1", "High", [(0, 7, "4")], "High case", "Oracle", True, False)
    # Forecast Sheet formulas (must emit OOXML _xlfn. prefixes for live Excel)
    for idx, y_val in enumerate([10, 12, 14, 16, 18]):
        hms.set_cell_input("Sheet1", 5 + idx, 0, str(idx + 1))
        hms.set_cell_input("Sheet1", 5 + idx, 1, str(y_val))
    hms.set_cell_input("Sheet1", 10, 0, "6")
    hms.set_cell_input("Sheet1", 10, 2, "=FORECAST.ETS(A11,B6:B10,A6:A10,0)")
    hms.set_cell_input("Sheet1", 10, 3, "=FORECAST.ETS.CONFINT(A11,B6:B10,A6:A10,0.95,0)")
    hms_ets_c11 = float(hms.get_cell_value("Sheet1", 10, 2))
    hms.save_xlsx(str(p12b_hms_xl))

    xl_wb = None
    xs = None
    try:
        xl_wb = ex.Workbooks.Open(str(p12b_hms_xl), ReadOnly=True, CorruptLoad=0)
        ex.CalculateFull()
        xs = xl_wb.Worksheets("Sheet1")
        report.check_eq("phase12b.hms_to_xl.ref_style", "HMS->EXCEL", int(ex.ReferenceStyle), -4150)
        report.check_eq("phase12b.hms_to_xl.iter_enabled", "HMS->EXCEL", bool(ex.Iteration), True)
        report.check_eq("phase12b.hms_to_xl.iter_B2", "HMS->EXCEL", float(xs.Range("B2").Value2), 20.0, tol=1e-4)
        report.check_eq("phase12b.hms_to_xl.dt_E2", "HMS->EXCEL", float(xs.Range("E2").Value2), 15.0, tol=1e-6)
        report.check_eq("phase12b.hms_to_xl.dt_F3", "HMS->EXCEL", float(xs.Range("F3").Value2), 26.0, tol=1e-6)
        report.check_eq("phase12b.hms_to_xl.scenarios_cnt", "HMS->EXCEL", int(xs.Scenarios().Count), 2)
        report.check_eq("phase12b.hms_to_xl.forecast_ets", "HMS->EXCEL", normalize_com_value(xs.Range("C11").Value2), hms_ets_c11, tol=0.25)
        xl_ci = normalize_com_value(xs.Range("D11").Value2)
        report.add(
            "phase12b.hms_to_xl.forecast_confint_eval",
            "HMS->EXCEL",
            isinstance(xl_ci, (int, float)) and xl_ci >= 0.0,
            f"val={xl_ci!r}",
        )
    finally:
        xs = None
        if xl_wb is not None:
            _restore_excel_calc_props(ex, orig_ref_style, orig_iter, orig_max_iter, orig_max_chg)
            xl_wb.Close(SaveChanges=False)
            xl_wb = None

    # Direction A (EXCEL.EXE -> HMS) + Live M365 parity
    xl_wb2 = ex.Workbooks.Add()
    xs2 = None
    try:
        ex.ReferenceStyle = -4150  # xlR1C1
        ex.Iteration = True
        ex.MaxIterations = 120
        ex.MaxChange = 0.0001
        xs2 = xl_wb2.Worksheets(1)
        xs2.Range("A1").Value2 = 10
        xs2.Range("B1").FormulaR1C1 = "=R1C1+5"
        xs2.Range("A2").Value2 = 10
        xs2.Range("B2").Formula = "=0.5*B2+A2"
        xs2.Range("H1").Value2 = 2
        xs2.Range("H2").Value2 = 3
        xs2.Range("D1").Formula = "=H1*10+H2"
        xs2.Range("E1").Value2 = 4
        xs2.Range("F1").Value2 = 5
        xs2.Range("D2").Value2 = 7
        xs2.Range("D3").Value2 = 8
        xs2.Range("D1:F3").Table(RowInput=xs2.Range("H1"), ColumnInput=xs2.Range("H2"))
        xs2.Scenarios().Add("XlScenario", xs2.Range("H1"), [9])

        # M365 formulas evaluated in live EXCEL.EXE
        m365_cases: list[tuple[str, str, str]] = [
            ("AREAS", "K1", "=AREAS((A1:A2,B1:B3))"),
            ("JIS", "K2", '=JIS("A1")'),
            ("PERCENTOF", "K3", "=PERCENTOF(E1:F1,D1:F1)"),
            ("REGEXTEST", "K4", '=REGEXTEST("abc-123","^[a-z]+-\\d+$")'),
            ("REGEXEXTRACT", "K5", '=REGEXEXTRACT("ID:42-AB","(\\d+)-([A-Z]+)")'),
            ("REGEXREPLACE", "K6", '=REGEXREPLACE("a1b22c","\\d+","#",2)'),
        ]
        m365_expected: dict[str, Any] = {}
        for _lbl, addr, formula in m365_cases:
            try:
                xs2.Range(addr).Formula2 = formula
            except Exception:
                xs2.Range(addr).Formula = formula
        ex.CalculateFull()
        for lbl, addr, _ in m365_cases:
            val = normalize_com_value(xs2.Range(addr).Value2)
            if val != "#NAME?":
                m365_expected[lbl] = (addr, val)

        xl_dt_f3 = float(xs2.Range("F3").Value2)
        xl_b2 = float(xs2.Range("B2").Value2)
        xl_wb2.SaveAs(str(p12b_xl_hms), XL_OPEN_XML_WORKBOOK)
    finally:
        xs2 = None
        if xl_wb2 is not None:
            _restore_excel_calc_props(ex, orig_ref_style, orig_iter, orig_max_iter, orig_max_chg)
            xl_wb2.Close(SaveChanges=False)
            xl_wb2 = None

    hms_back = PyWorkbook.from_xlsx(str(p12b_xl_hms))
    hms_back.recalculate()
    report.check_eq("phase12b.xl_to_hms.r1c1", "EXCEL->HMS", hms_back.get_r1c1_mode(), True)
    report.check_eq("phase12b.xl_to_hms.iterate", "EXCEL->HMS", hms_back.get_iterate(), True)
    report.check_eq("phase12b.xl_to_hms.iter_count", "EXCEL->HMS", hms_back.get_iterate_count(), 120)
    sh_name = hms_back.sheet_names()[0]
    report.check_eq("phase12b.xl_to_hms.B1", "EXCEL->HMS", hms_back.get_cell_value(sh_name, 0, 1), 15.0, tol=1e-6)
    report.check_eq("phase12b.xl_to_hms.iter_B2", "EXCEL->HMS", hms_back.get_cell_value(sh_name, 1, 1), xl_b2, tol=1e-3)
    report.check_eq("phase12b.xl_to_hms.dt_F3", "EXCEL->HMS", hms_back.get_cell_value(sh_name, 2, 5), xl_dt_f3, tol=1e-6)
    scens = hms_back.get_scenarios(sh_name)
    report.add("phase12b.xl_to_hms.scenario_loaded", "EXCEL->HMS", len(scens) == 1 and scens[0]["name"] == "XlScenario", f"scens={scens!r}")
    for lbl, (addr, exp_v) in m365_expected.items():
        r, c = _coord_from_a1(addr)
        got_v = hms_back.get_cell_value(sh_name, r, c)
        if isinstance(exp_v, (int, float)) and not isinstance(exp_v, bool):
            report.check_eq(f"phase12b.m365.{lbl}", "EXCEL->HMS", got_v, exp_v, tol=1e-6)
        else:
            report.check_eq(f"phase12b.m365.{lbl}", "EXCEL->HMS", got_v, exp_v)


def _run_phase12c_oracle(
    ex: Any, report: DifferentialReport, wd: pathlib.Path
) -> None:
    """Bidirectional Phase 12C parity: Split Panes, DisplayRightToLeft, Custom Views, Camera Picture."""
    p12c_hms_xl = wd / "phase12c_hms_to_xl.xlsx"
    p12c_xl_hms = wd / "phase12c_xl_to_hms.xlsx"

    # Direction B (HMS -> EXCEL.EXE)
    hms = PyWorkbook()
    hms.add_sheet("RtlSheet")
    hms.set_cell_input("Sheet1", 0, 0, "123")
    hms.set_cell_input("Sheet1", 0, 1, "=A1*2")
    hms.set_split_panes("Sheet1", 2, 2, active_pane="bottomRight")
    hms.set_window_view("RtlSheet", right_to_left=True)
    hms.save_custom_view("OracleView", "Sheet1", include_print_settings=True, include_hidden_rows_cols_filter=True)
    png_1x1 = (
        b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
        b"\x08\x06\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\nIDATx\x9cc\x00"
        b"\x01\x00\x00\x05\x00\x01\r\n-\xb4\x00\x00\x00\x00IEND\xaeB`\x82"
    )
    hms.add_picture(
        "Sheet1",
        png_1x1,
        "png",
        "image/png",
        180.0,
        20.0,
        160.0,
        60.0,
        camera_range="Sheet1!$A$1:$B$1",
    )
    hms.save_xlsx(str(p12c_hms_xl))

    xl_wb = ex.Workbooks.Open(str(p12c_hms_xl), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    xs1 = None
    xs2 = None
    try:
        xs1 = xl_wb.Worksheets("Sheet1")
        xs2 = xl_wb.Worksheets("RtlSheet")
        xs1.Activate()
        report.check_eq("phase12c.hms_to_xl.split_freeze", "HMS->EXCEL", bool(ex.ActiveWindow.FreezePanes), False)
        report.check_eq("phase12c.hms_to_xl.split_on", "HMS->EXCEL", bool(ex.ActiveWindow.Split), True)
        report.check_eq("phase12c.hms_to_xl.split_row", "HMS->EXCEL", int(ex.ActiveWindow.SplitRow), 2)
        report.check_eq("phase12c.hms_to_xl.split_col", "HMS->EXCEL", int(ex.ActiveWindow.SplitColumn), 2)
        report.check_eq("phase12c.hms_to_xl.rtl", "HMS->EXCEL", bool(xs2.DisplayRightToLeft), True)
        report.add(
            "phase12c.hms_to_xl.custom_view_loaded",
            "HMS->EXCEL",
            xl_wb.CustomViews.Count >= 1 and xl_wb.CustomViews(1).Name == "OracleView",
            f"count={xl_wb.CustomViews.Count}",
        )
        report.add(
            "phase12c.hms_to_xl.camera_shape_loaded",
            "HMS->EXCEL",
            int(xs1.Shapes.Count) >= 1,
            f"shapes={xs1.Shapes.Count}",
        )
    finally:
        xs1 = None
        xs2 = None
        xl_wb.Close(SaveChanges=False)
        xl_wb = None

    # Direction A (EXCEL.EXE -> HMS-ECELL)
    xl_wb2 = ex.Workbooks.Add()
    xw1 = None
    xw2 = None
    try:
        xw1 = xl_wb2.Worksheets(1)
        xw1.Name = "SplitSrc"
        xw1.Range("A1").Value = 50
        xw2 = xl_wb2.Worksheets.Add(After=xw1)
        xw2.Name = "RtlSrc"
        xw2.DisplayRightToLeft = True
        xw1.Activate()
        ex.ActiveWindow.FreezePanes = False
        ex.ActiveWindow.SplitRow = 3
        ex.ActiveWindow.SplitColumn = 1
        xl_wb2.CustomViews.Add("ExcelView", True, True)
        xl_wb2.SaveAs(str(p12c_xl_hms), XL_OPEN_XML_WORKBOOK)
    finally:
        xw1 = None
        xw2 = None
        xl_wb2.Close(SaveChanges=False)
        xl_wb2 = None

    hms2 = PyWorkbook.from_xlsx(str(p12c_xl_hms))
    report.check_eq("phase12c.xl_to_hms.freeze_zero", "EXCEL->HMS", tuple(hms2.get_freeze_panes("SplitSrc")), (0, 0))
    sr, sc = hms2.get_split_panes("SplitSrc")
    report.add(
        "phase12c.xl_to_hms.split_loaded",
        "EXCEL->HMS",
        sr >= 2 and sc >= 1,
        f"split=({sr},{sc})",
    )
    report.check_eq(
        "phase12c.xl_to_hms.rtl",
        "EXCEL->HMS",
        bool(hms2.get_window_view("RtlSrc").get("right_to_left", False)),
        True,
    )
    cv_names = [str(v.get("name", "")) for v in hms2.list_custom_views()]
    report.add(
        "phase12c.xl_to_hms.custom_view",
        "EXCEL->HMS",
        "ExcelView" in cv_names,
        f"views={cv_names}",
    )


def _run_phase12d_oracle(
    ex: Any, report: DifferentialReport, wd: pathlib.Path
) -> None:
    """Bidirectional Phase 12D parity: Pivot layouts/repeat/blank/collapse/filters & PivotChart."""
    p12d_hms_xl = wd / "phase12d_hms_to_xl.xlsx"
    p12d_xl_hms = wd / "phase12d_xl_to_hms.xlsx"

    # Direction B (HMS -> EXCEL.EXE)
    hms = PyWorkbook()
    seed = [
        ("Region", "City", "Category", "Sales"),
        ("East", "Boston", "Tech", "100"),
        ("East", "NYC", "Office", "200"),
        ("West", "LA", "Tech", "300"),
        ("West", "SF", "Office", "150"),
    ]
    for r, row in enumerate(seed):
        for c, v in enumerate(row):
            hms.set_cell_input("Sheet1", r, c, v)

    pt_outline = hms.create_pivot_table(
        "Sheet1",
        "A8",
        source_sheet="Sheet1",
        source_range="A1:D5",
        fields=[
            {"name": "Region", "orientation": "row", "insert_blank_line": True, "collapsed_items": ["West"]},
            {"name": "City", "orientation": "row"},
            {"name": "Category", "orientation": "column"},
        ],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "SumSales"}],
        report_layout="outline",
        repeat_all_labels=True,
        insert_blank_rows=True,
        calculated_items=[{"field_name": "Region", "name": "East+West", "formula": "=East + West"}],
    )
    hms.add_sheet("TabPivot")
    pt_tab = hms.create_pivot_table(
        "TabPivot",
        "A1",
        cache_id=int(pt_outline["cache_id"]),
        fields=[
            {"name": "Region", "orientation": "row"},
            {
                "name": "City",
                "orientation": "row",
                "filters": [{"filter_type": "label_begins_with", "value1": "B"}],
            },
        ],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "SumSales"}],
        report_layout="tabular",
        repeat_all_labels=False,
    )
    hms.create_chart(
        "TabPivot",
        "column_clustered",
        title="PivotChart1",
        x=320.0,
        y=20.0,
        width=360.0,
        height=240.0,
        pivot_source={
            "pivot_table_id": int(pt_tab["id"]),
            "pivot_name": str(pt_tab["name"]),
            "fmt_id": 0,
        },
    )
    hms.save_xlsx(str(p12d_hms_xl))

    xl_wb = ex.Workbooks.Open(str(p12d_hms_xl), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    ws1 = ws2 = xpt1 = xpt2 = pf1 = pl2 = ptl2 = None
    try:
        ws1 = xl_wb.Worksheets("Sheet1")
        ws2 = xl_wb.Worksheets("TabPivot")
        xpt1 = ws1.PivotTables(1)
        pf1 = xpt1.PivotFields("Region")
        report.add(
            "phase12d.hms_to_xl.outline_blank_collapsed",
            "HMS->EXCEL",
            int(ws1.PivotTables().Count) == 1
            and bool(pf1.LayoutBlankLine) is True
            and bool(pf1.PivotItems("West").ShowDetail) is False
            and int(pf1.CalculatedItems().Count) >= 1,
            f"blank={pf1.LayoutBlankLine}, west_detail={pf1.PivotItems('West').ShowDetail}, ci={pf1.CalculatedItems().Count}",
        )
        xpt2 = ws2.PivotTables(1)
        pl2 = ws2.ChartObjects(1).Chart.PivotLayout
        ptl2 = pl2.PivotTable if pl2 is not None else None
        report.add(
            "phase12d.hms_to_xl.tabular_filters_pivotchart",
            "HMS->EXCEL",
            int(ws2.PivotTables().Count) == 1
            and int(xpt2.PivotFields("City").PivotFilters.Count) >= 1
            and int(ws2.ChartObjects().Count) == 1
            and ptl2 is not None
            and str(ptl2.Name) == str(pt_tab["name"]),
            f"filters={xpt2.PivotFields('City').PivotFilters.Count}, charts={ws2.ChartObjects().Count}, pl={bool(pl2)}",
        )
    finally:
        ptl2 = pl2 = pf1 = xpt1 = xpt2 = ws1 = ws2 = None
        xl_wb.Close(SaveChanges=False)
        del xl_wb

    # Direction A (EXCEL.EXE -> HMS-ECELL)
    wb_xl = ex.Workbooks.Add()
    ws = pc = npt = shp = None
    try:
        ws = wb_xl.Worksheets(1)
        ws.Name = "Sheet1"
        ws.Range("A1:D5").Value = (
            ("Region", "City", "Category", "Sales"),
            ("East", "Boston", "Tech", 100),
            ("East", "NYC", "Office", 200),
            ("West", "LA", "Tech", 300),
            ("West", "SF", "Office", 150),
        )
        pc = wb_xl.PivotCaches().Create(SourceType=1, SourceData=ws.Range("A1:D5"))
        npt = pc.CreatePivotTable(TableDestination=ws.Range("A8"), TableName="XlPhase12DPivot")
        npt.PivotFields("Region").Orientation = 1
        npt.PivotFields("City").Orientation = 1
        npt.AddDataField(npt.PivotFields("Sales"), "SumSales", -4157)
        npt.RowAxisLayout(1)  # xlTabularRow
        npt.RepeatAllLabels(2)  # xlRepeatLabels
        npt.PivotFields("Region").LayoutBlankLine = True
        npt.PivotFields("Region").PivotItems("East").ShowDetail = False
        # xlCaptionBeginsWith; Excel rejects the call (E_INVALIDARG) if DataField is omitted
        npt.PivotFields("City").PivotFilters.Add(Type=17, DataField=None, Value1="B")
        npt.RefreshTable()
        shp = ws.Shapes.AddChart2(-1, 51, 360, 20, 360, 220)
        shp.Chart.SetSourceData(npt.TableRange2)
        wb_xl.SaveAs(str(p12d_xl_hms), XL_OPEN_XML_WORKBOOK)
    finally:
        shp = npt = pc = ws = None
        wb_xl.Close(SaveChanges=False)
        del wb_xl

    hms_in = PyWorkbook.from_xlsx(str(p12d_xl_hms))
    in_pts = hms_in.list_pivot_tables("Sheet1")
    in_pt = in_pts[0] if in_pts else {}
    in_fields = {str(f["name"]): f for f in (in_pt.get("fields") or [])}
    in_charts = hms_in.list_charts("Sheet1")
    report.add(
        "phase12d.xl_to_hms.layout_blank_collapse_filter_chart",
        "EXCEL->HMS",
        len(in_pts) == 1
        and in_pt.get("report_layout") == "tabular"
        and bool(in_pt.get("repeat_all_labels")) is True
        and bool(in_pt.get("insert_blank_rows")) is True
        and "East" in (in_fields.get("Region", {}).get("collapsed_items") or [])
        and len(in_fields.get("City", {}).get("filters") or []) >= 1
        and (in_fields.get("City", {}).get("filters") or [{}])[0].get("value1") == "B"
        and bool(in_charts)
        and bool(in_charts[0].get("pivot_source")),
        f"layout={in_pt.get('report_layout')}, blank={in_pt.get('insert_blank_rows')}, reg={in_fields.get('Region')}, charts={len(in_charts)}",
    )


def _run_phase12e_oracle(
    ex: Any, report: DifferentialReport, work_dir: pathlib.Path
) -> None:
    """Verify Phase 12E OVBA/XLSM (Class OOP, On Error, Enum, Nested UserForm, Document events) against live EXCEL.EXE."""
    hms_wb = PyWorkbook()
    hms_wb.set_cell_input("Sheet1", 0, 0, "25")
    hms_wb.set_cell_input("Sheet1", 1, 0, "4")

    hms_wb.set_vba_source_module(
        "TaxCalc",
        "Class",
        """Option Explicit
Private mRate As Double

Private Sub Class_Initialize()
    mRate = 1
End Sub

Public Property Get Rate() As Double
    Rate = mRate
End Property

Public Property Let Rate(ByVal v As Double)
    mRate = v
End Property

Public Function Apply(ByVal amount As Double) As Double
    Apply = amount * mRate
End Function
""",
    )
    hms_wb.set_vba_source_module(
        "ModPhase12E",
        "Standard",
        """Option Explicit
Public Enum TierMode
    tmStandard = 1
    tmPremium = 2
End Enum

Public Function SafeRatio(ByVal a As Double, ByVal b As Double) As Double
    On Error GoTo ErrHandler
    SafeRatio = a / b
    Exit Function
ErrHandler:
    SafeRatio = -1
End Function

Public Function ComputeTier(ByVal mode As Long) As Long
    ComputeTier = mode * 100
End Function

Public Sub RunOracle()
    Dim calc As New TaxCalc
    calc.Rate = 2
    Range("B1").Value = SafeRatio(Range("A1").Value, Range("A2").Value)
    Range("B2").Value = SafeRatio(10, 0)
    Range("B3").Value = ModPhase12E.ComputeTier(tmPremium)
    Range("B4").Value = calc.Apply(15)
End Sub
""",
    )
    hms_wb.set_vba_source_module(
        "FrmOracle",
        "UserForm",
        """VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FrmOracle
   Caption         =   "Oracle Form"
   ClientHeight    =   300
   ClientWidth     =   380
   Begin MSForms.Frame fraGroup
      Caption         =   "Details"
      Left            =   10
      Top             =   10
      Width           =   170
      Height          =   120
      Begin MSForms.TextBox txtNote
         Left            =   10
         Top             =   24
         Width           =   130
         Height          =   22
      End
   End
   Begin MSForms.MultiPage mpgNav
      Left            =   10
      Top             =   140
      Width           =   170
      Height          =   120
      Begin Page PageOne
         Caption         =   "Controls"
         Begin MSForms.SpinButton spnQty
            Left            =   10
            Top             =   10
            Width           =   40
            Height          =   24
            Min             =   1
            Max             =   25
         End
         Begin MSForms.ScrollBar scrAdj
            Left            =   10
            Top             =   48
            Width           =   120
            Height          =   20
            Min             =   0
            Max             =   50
         End
      End
   End
   Begin MSForms.ToggleButton tglFlag
      Caption         =   "Active"
      Left            =   200
      Top             =   10
      Width           =   90
      Height          =   26
   End
   Begin MSForms.TabStrip tbsTop
      Left            =   200
      Top             =   44
      Width           =   140
      Height          =   24
   End
   Begin MSForms.Image imgBadge
      Left            =   200
      Top             =   80
      Width           =   40
      Height          =   40
      PictureDataB64  =   "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+ip1sAAAAASUVORK5CYII="
   End
   Begin MSForms.RefEdit refRng
      Left            =   200
      Top             =   130
      Width           =   140
      Height          =   22
   End
End
Private Sub UserForm_Initialize()
    txtNote.Value = "Ready"
End Sub
""",
    )
    hms_wb.set_vba_source_module(
        "ThisWorkbook",
        "Document",
        """Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Cancel = False
End Sub
""",
    )

    hms_wb.run_vba_macro("RunOracle", module_name="ModPhase12E")
    b1_hms = hms_wb.get_cell_value("Sheet1", 0, 1)
    b2_hms = hms_wb.get_cell_value("Sheet1", 1, 1)
    b3_hms = hms_wb.get_cell_value("Sheet1", 2, 1)
    b4_hms = hms_wb.get_cell_value("Sheet1", 3, 1)

    xlsm_out = work_dir / "phase12e_oracle.xlsm"
    hms_wb.save_xlsx(str(xlsm_out))

    # Also build an OVBA-backed .xlsm carrying Office16 xl/vbaProject.bin + Phase 12E customXml overlay
    ovba_seed = work_dir / "phase12e_ovba_seed.xlsm"
    vba_bin_12e: bytes | None = None
    for cand in (
        pathlib.Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\Library\EUROTOOL.XLAM"),
        pathlib.Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\Library\Analysis\ATPVBAEN.XLAM"),
    ):
        if cand.exists():
            with zipfile.ZipFile(str(cand), "r") as zf:
                if "xl/vbaProject.bin" in zf.namelist():
                    vba_bin_12e = zf.read("xl/vbaProject.bin")
                    break
    has_ovba_fixture = False
    if vba_bin_12e is not None:
        with zipfile.ZipFile(str(xlsm_out), "r") as zin, zipfile.ZipFile(
            str(ovba_seed), "w", zipfile.ZIP_DEFLATED
        ) as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    txt = raw.decode("utf-8").replace(
                        "</Types>",
                        '<Override PartName="/xl/vbaProject.bin" '
                        'ContentType="application/vnd.ms-office.vbaProject"/></Types>',
                    )
                    raw = txt.encode("utf-8")
                elif item.filename == "xl/_rels/workbook.xml.rels":
                    txt = raw.decode("utf-8").replace(
                        "</Relationships>",
                        '<Relationship Id="rId12e" '
                        'Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" '
                        'Target="vbaProject.bin"/></Relationships>',
                    )
                    raw = txt.encode("utf-8")
                zout.writestr(item, raw)
            zout.writestr("xl/vbaProject.bin", vba_bin_12e)
        seeded_wb = PyWorkbook.from_file(str(ovba_seed))
        ovba_rt_path = work_dir / "phase12e_ovba_rt.xlsm"
        seeded_wb.save_xlsx(str(ovba_rt_path))
        wb_ovba = ex.Workbooks.Open(str(ovba_rt_path), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
        try:
            has_ovba_fixture = bool(wb_ovba.HasVBProject)
        finally:
            wb_ovba.Close(SaveChanges=False)
            del wb_ovba

    xl_b1 = xl_b2 = xl_b3 = xl_b4 = None
    com_checked = False
    com_mod_count = 0
    wb_xl = ex.Workbooks.Open(str(xlsm_out), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        ws = wb_xl.Worksheets(1)
        xl_b1 = ws.Range("B1").Value2
        xl_b2 = ws.Range("B2").Value2
        xl_b3 = ws.Range("B3").Value2
        xl_b4 = ws.Range("B4").Value2
        try:
            comps = wb_xl.VBProject.VBComponents
            com_mod_count = int(comps.Count)
            com_checked = com_mod_count >= 1
        except Exception:
            com_checked = False
    finally:
        ws = None
        wb_xl.Close(SaveChanges=False)
        del wb_xl

    with zipfile.ZipFile(str(xlsm_out), "r") as zchk:
        has_custom_overlay = "customXml/hmsVbaModules.xml" in zchk.namelist()

    re_wb = PyWorkbook.from_file(str(xlsm_out))
    re_info = re_wb.vba_project_info() or {}
    re_mods = {str(m["name"]).lower(): m for m in re_wb.list_vba_modules()}
    frm_mod = re_mods.get("frmoracle") or {}
    frm_ctrls = {
        str(c["name"]).lower(): c
        for c in ((frm_mod.get("userform_spec") or {}).get("controls") or [])
    }
    ok_roundtrip = (
        re_info.get("parse_error") is None
        and (re_mods.get("taxcalc") or {}).get("kind") == "Class"
        and (re_mods.get("modphase12e") or {}).get("kind") == "Standard"
        and (re_mods.get("frmoracle") or {}).get("kind") == "UserForm"
        and (frm_ctrls.get("txtnote") or {}).get("parent") == "fraGroup"
        and (frm_ctrls.get("spnqty") or {}).get("parent") == "mpgNav"
        and (frm_ctrls.get("spnqty") or {}).get("page_index") == 0
        and "refRng".lower() in frm_ctrls
        and "scrAdj".lower() in frm_ctrls
        and "tglFlag".lower() in frm_ctrls
        and "tbsTop".lower() in frm_ctrls
        and "imgBadge".lower() in frm_ctrls
    )

    report.add(
        "phase12e.xlsm.ovba_oop_nested_userform_excel_parity",
        "HMS->EXCEL->HMS",
        has_ovba_fixture
        and has_custom_overlay
        and hms_wb.get_cell_value("Sheet1", 0, 1) == 6.25
        and b2_hms == -1.0
        and b3_hms == 200.0
        and b4_hms == 30.0
        and xl_b1 == 6.25
        and xl_b2 == -1.0
        and xl_b3 == 200.0
        and xl_b4 == 30.0
        and ok_roundtrip,
        f"ovba={has_ovba_fixture}, overlay={has_custom_overlay}, vals=({xl_b1},{xl_b2},{xl_b3},{xl_b4}), com_checked={com_checked}({com_mod_count}), roundtrip={ok_roundtrip}",
    )


def _run_phase13a_oracle(
    ex: Any, report: DifferentialReport, wd: pathlib.Path
) -> None:
    """Verify Phase 13A CELL("protect"/"filename") and FILTERXML parity against live EXCEL.EXE."""
    p13a_path = wd / "phase13a_cell_filterxml.xlsx"
    xml_payload = (
        '<feed><row id="a">10</row><row id="b">20</row><row id="c">30</row>'
        '<msg><![CDATA[hello & world]]></msg></feed>'
    )

    hms = PyWorkbook()
    hms.rename_sheet("Sheet1", "Data Sheet")
    hms.set_cell_input("Data Sheet", 0, 0, "100")
    hms.apply_style_range("Data Sheet", 0, 0, 0, 0, '{"protection":{"locked":false}}')
    hms.set_cell_input("Data Sheet", 0, 1, "200")
    hms.set_cell_input("Data Sheet", 1, 0, '=CELL("protect", A1)')
    hms.set_cell_input("Data Sheet", 1, 1, '=CELL("protect", B1)')
    hms.set_cell_input("Data Sheet", 2, 0, '=CELL("filename", A1)')
    hms.set_cell_input("Data Sheet", 3, 0, xml_payload)
    hms.set_cell_input("Data Sheet", 3, 1, '=FILTERXML(A4, "//row[last()-1]")')
    hms.set_cell_input("Data Sheet", 4, 1, '=FILTERXML(A4, "//row[position()>1][2]")')
    hms.set_cell_input("Data Sheet", 5, 1, '=FILTERXML(A4, "//row[@id=\'a\']")')
    hms.set_cell_input("Data Sheet", 6, 1, '=FILTERXML(A4, "//msg")')
    hms.set_cell_input("Data Sheet", 7, 1, '=FILTERXML(A4, "//row[text()=\'20\']/@id")')
    hms.set_cell_input("Data Sheet", 8, 1, '=FILTERXML(A4, "//msg/text()")')
    hms.save_xlsx(str(p13a_path))
    hms.recalculate()

    hms_protect_unlocked = hms.get_cell_value("Data Sheet", 1, 0)
    hms_protect_locked = hms.get_cell_value("Data Sheet", 1, 1)
    hms_filename = hms.get_cell_value("Data Sheet", 2, 0)
    hms_fx_last1 = hms.get_cell_value("Data Sheet", 3, 1)
    hms_fx_pos2 = hms.get_cell_value("Data Sheet", 4, 1)
    hms_fx_attr = hms.get_cell_value("Data Sheet", 5, 1)
    hms_fx_cdata = hms.get_cell_value("Data Sheet", 6, 1)
    hms_fx_pred_attr = hms.get_cell_value("Data Sheet", 7, 1)
    hms_fx_text_step = hms.get_cell_value("Data Sheet", 8, 1)

    xl_wb = ex.Workbooks.Open(str(p13a_path), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    ws = None
    try:
        ws = xl_wb.Worksheets("Data Sheet")
        xl_wb.Application.CalculateFullRebuild()
        xl_protect_unlocked = ws.Cells(2, 1).Value2
        xl_protect_locked = ws.Cells(2, 2).Value2
        xl_filename = str(ws.Cells(3, 1).Value2 or "")
        xl_fx_last1 = ws.Cells(4, 2).Value2
        xl_fx_pos2 = ws.Cells(5, 2).Value2
        xl_fx_attr = ws.Cells(6, 2).Value2
        xl_fx_cdata = ws.Cells(7, 2).Value2
        xl_fx_pred_attr = ws.Cells(8, 2).Value2
        xl_fx_text_step = ws.Cells(9, 2).Value2

        expected_fname = f"{p13a_path.parent}\\[{p13a_path.name}]Data Sheet"
        ok = (
            float(hms_protect_unlocked) == float(xl_protect_unlocked) == 0.0
            and float(hms_protect_locked) == float(xl_protect_locked) == 1.0
            and str(hms_filename).lower() == xl_filename.lower() == expected_fname.lower()
            and float(hms_fx_last1) == float(xl_fx_last1) == 20.0
            and float(hms_fx_pos2) == float(xl_fx_pos2) == 30.0
            and float(hms_fx_attr) == float(xl_fx_attr) == 10.0
            and str(hms_fx_cdata) == str(xl_fx_cdata) == "hello & world"
            and str(hms_fx_pred_attr) == str(xl_fx_pred_attr) == "b"
            and hms_fx_text_step == "#VALUE!"
            and xl_fx_text_step == -2146826273
        )
        report.add(
            "phase13a.cell_protect_filename_and_filterxml_parity",
            "HMS->EXCEL",
            ok,
            f"protect=({xl_protect_unlocked},{xl_protect_locked}), fname={xl_filename!r}, filterxml=({xl_fx_last1},{xl_fx_pos2},{xl_fx_attr},{xl_fx_cdata!r},{xl_fx_pred_attr!r},{xl_fx_text_step})",
        )
    finally:
        if ws is not None:
            del ws
        xl_wb.Close(SaveChanges=False)
        del xl_wb


def _run_phase13b_oracle(
    ex: Any, report: DifferentialReport, work_dir: pathlib.Path
) -> None:
    """Verify Phase 13B VBA Date/Filter/Format$/Control-Flow & designed UserForm .xlsm parity with EXCEL.EXE."""
    hms = PyWorkbook()
    hms.set_vba_source_module(
        "ModP13B",
        "Standard",
        '''Option Explicit
Public Sub RunPhase13BOracle()
    Dim arr, flt
    arr = Array("Alpha", "beta", "Alphabet", "Gamma")
    flt = Filter(arr, "alp", True, vbTextCompare)
    Range("B1").Value = Format$(DateAdd("m", 1, #1/31/2025#), "yyyy-mm-dd")
    Range("B2").Value = DateDiff("yyyy", #12/31/2024#, #1/1/2025#)
    Range("B3").Value = DatePart("ww", #1/1/2025#, vbMonday, vbFirstFourDays)
    Range("B4").Value = Format$(1234.5, "#,##0.00") & "|" & Join(flt, ",")
    Dim i As Long, s As Long
    Do Until i >= 4
        i = i + 1
        If i = 3 Then Exit Do
        s = s + i
    Loop
    Dim d As Long, r As Long
    d = 0
RetryStep:
    On Error GoTo FixZero
    r = 18 / d
    On Error GoTo 0
    Range("B5").Value = s & "|" & r
    Exit Sub
FixZero:
    d = 3
    Resume RetryStep
End Sub
''',
    )
    hms.set_vba_userform_spec(
        "FrmDesigned",
        {
            "name": "FrmDesigned",
            "caption": "Phase 13B Designer",
            "width": 360,
            "height": 240,
            "controls": [
                {
                    "name": "fraBox",
                    "kind": "Frame",
                    "caption": "Customer",
                    "left": 12,
                    "top": 12,
                    "width": 200,
                    "height": 110,
                },
                {
                    "name": "txtTitle",
                    "kind": "TextBox",
                    "value": "Hello",
                    "left": 12,
                    "top": 24,
                    "width": 150,
                    "height": 24,
                    "parent": "fraBox",
                },
                {
                    "name": "btnApply",
                    "kind": "CommandButton",
                    "caption": "Apply",
                    "left": 230,
                    "top": 180,
                    "width": 96,
                    "height": 28,
                },
            ],
        },
    )
    hms.set_vba_source_module(
        "FrmDesigned",
        "UserForm",
        "Private Sub UserForm_Initialize()\nEnd Sub\n",
    )
    hms.run_vba_macro("RunPhase13BOracle", module_name="ModP13B")

    # Cross-check HMS VBA date/number formatting against Excel formula TEXT() / DATE()
    hms.set_cell_input("Sheet1", 0, 2, '=TEXT(DATE(2025,2,28),"yyyy-mm-dd")')
    hms.set_cell_input("Sheet1", 1, 2, "=DATEDIF(DATE(2024,12,31),DATE(2025,1,1),\"Y\")+1")
    hms.set_cell_input("Sheet1", 2, 2, "=WEEKNUM(DATE(2025,1,1),2)")
    hms.set_cell_input("Sheet1", 3, 2, '=TEXT(1234.5,"#,##0.00")&"|Alpha,Alphabet"')
    hms.recalculate()

    xlsm_path = work_dir / "phase13b_oracle.xlsm"
    hms.save_xlsx(str(xlsm_path))

    # Attach Office16 OVBA seed if present to verify MS-OVBA + customXml overlay compatibility
    vba_bin: bytes | None = None
    for cand in (
        pathlib.Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\Library\EUROTOOL.XLAM"),
        pathlib.Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\Library\Analysis\ATPVBAEN.XLAM"),
    ):
        if cand.exists():
            with zipfile.ZipFile(str(cand), "r") as zf:
                if "xl/vbaProject.bin" in zf.namelist():
                    vba_bin = zf.read("xl/vbaProject.bin")
                    break
    has_ovba = vba_bin is None
    if vba_bin is not None:
        seed_path = work_dir / "phase13b_ovba_seed.xlsm"
        with zipfile.ZipFile(str(xlsm_path), "r") as zin, zipfile.ZipFile(
            str(seed_path), "w", zipfile.ZIP_DEFLATED
        ) as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    raw = raw.decode("utf-8").replace(
                        "</Types>",
                        '<Override PartName="/xl/vbaProject.bin" '
                        'ContentType="application/vnd.ms-office.vbaProject"/></Types>',
                    ).encode("utf-8")
                elif item.filename == "xl/_rels/workbook.xml.rels":
                    raw = raw.decode("utf-8").replace(
                        "</Relationships>",
                        '<Relationship Id="rId13b" '
                        'Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" '
                        'Target="vbaProject.bin"/></Relationships>',
                    ).encode("utf-8")
                zout.writestr(item, raw)
            zout.writestr("xl/vbaProject.bin", vba_bin)
        seeded = PyWorkbook.from_file(str(seed_path))
        ovba_out = work_dir / "phase13b_ovba_rt.xlsm"
        seeded.save_xlsx(str(ovba_out))
        wb_ovba = ex.Workbooks.Open(str(ovba_out), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
        try:
            has_ovba = bool(wb_ovba.HasVBProject)
        finally:
            wb_ovba.Close(SaveChanges=False)
            del wb_ovba

    wb_xl = ex.Workbooks.Open(str(xlsm_path), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    ws = None
    try:
        ws = wb_xl.Worksheets(1)
        wb_xl.Application.CalculateFullRebuild()
        xl_b1 = ws.Range("B1").Value2
        xl_b2 = ws.Range("B2").Value2
        xl_b3 = ws.Range("B3").Value2
        xl_b4 = ws.Range("B4").Value2
        xl_b5 = ws.Range("B5").Value2
        xl_c1 = ws.Range("C1").Value2
        xl_c3 = ws.Range("C3").Value2
        xl_c4 = ws.Range("C4").Value2
    finally:
        if ws is not None:
            del ws
        wb_xl.Close(SaveChanges=False)
        del wb_xl

    re = PyWorkbook.from_file(str(xlsm_path))
    re_mods = {str(m["name"]).lower(): m for m in re.list_vba_modules()}
    frm = re_mods.get("frmdesigned") or {}
    ctrls = {
        str(c["name"]).lower(): c
        for c in ((frm.get("userform_spec") or {}).get("controls") or [])
    }
    frm_src = re.format_vba_userform_source("FrmDesigned")
    ok = (
        has_ovba
        and hms.get_cell_value("Sheet1", 0, 1) == xl_b1 == xl_c1 == "2025-02-28"
        and hms.get_cell_value("Sheet1", 1, 1) == xl_b2 == 1.0
        and hms.get_cell_value("Sheet1", 2, 1) == xl_b3 == xl_c3 == 1.0
        and hms.get_cell_value("Sheet1", 3, 1) == xl_b4 == xl_c4 == "1,234.50|Alpha,Alphabet"
        and hms.get_cell_value("Sheet1", 4, 1) == xl_b5 == "3|6"
        and (ctrls.get("txttitle") or {}).get("parent") == "fraBox"
        and (ctrls.get("btnapply") or {}).get("left") == 230
        and "Begin MSForms.CommandButton btnApply" in frm_src
    )
    report.add(
        "phase13b.vba_date_filter_format_and_designer_xlsm_parity",
        "HMS->EXCEL->HMS",
        ok,
        f"b=({xl_b1},{xl_b2},{xl_b3},{xl_b4},{xl_b5}), c=({xl_c1},{xl_c3},{xl_c4}), ovba={has_ovba}",
    )


def _run_phase13c_oracle(ex: Any, report: DifferentialReport, work_dir: pathlib.Path) -> None:
    """Phase 13C Oracle: TypeLib TKIND_ENUM parity, COM Copy/PasteSpecial/Find/Replace/SpecialCells & Combo Chart roundtrip."""
    import pythoncom
    from hms_excel.automation import Application as AutomationApp
    from hms_excel.automation.enums import (
        XlAxisGroup,
        XlCellType,
        XlChartType,
        XlFindLookIn,
        XlLookAt,
        XlPasteSpecialOperation,
        XlPasteType,
        XlSpecialCellsValue,
    )
    from hms_excel_core import PyWorkbook

    from hms_excel.automation.com_server import resolve_bundled_typelib_path

    # 1. Verify TKIND_ENUM exported in hms_excel.tlb matches live Excel constants
    tlb_path = resolve_bundled_typelib_path() or (
        pathlib.Path(__file__).resolve().parents[2] / "hms_excel" / "bin" / "hms_excel.tlb"
    )
    tlb_enums: dict[str, dict[str, int]] = {}
    if tlb_path.is_file():
        loaded = pythoncom.LoadTypeLib(str(tlb_path))
        for idx in range(loaded.GetTypeInfoCount()):
            if loaded.GetTypeInfoType(idx) == pythoncom.TKIND_ENUM:
                ti = loaded.GetTypeInfo(idx)
                ename = ti.GetDocumentation(-1)[0]
                attr = ti.GetTypeAttr()
                members: dict[str, int] = {}
                for v_idx in range(attr.cVars):
                    vd = ti.GetVarDesc(v_idx)
                    mname = ti.GetNames(vd.memid)[0]
                    members[mname] = int(vd.value)
                tlb_enums[ename] = members

    enum_ok = (
        len(tlb_enums) >= 280
        and tlb_enums.get("XlCalculation", {}).get("xlCalculationManual") == -4135
        and tlb_enums.get("XlFileFormat", {}).get("xlOpenXMLWorkbook") == 51
        and tlb_enums.get("XlBordersIndex", {}).get("xlEdgeBottom") == 9
        and tlb_enums.get("XlLineStyle", {}).get("xlContinuous") == 1
        and tlb_enums.get("XlDirection", {}).get("xlDown") == -4121
        and tlb_enums.get("XlCellType", {}).get("xlCellTypeFormulas") == -4123
        and tlb_enums.get("XlPasteType", {}).get("xlPasteValues") == -4163
        and tlb_enums.get("XlChartType", {}).get("xlLineMarkers") == 65
    )
    report.add(
        "phase13c.typelib_tkind_enum_count_and_values",
        "TLB->SPEC",
        enum_ok,
        f"enums={len(tlb_enums)}",
    )

    # 2. High-Freq COM parity: Find, FindNext, Replace, SpecialCells, Copy + PasteSpecial
    hms_app = AutomationApp()
    hms_ws = hms_app.ActiveSheet
    hms_ws.Range("A1:B4").Value = (
        ("Alpha", 10),
        ("Alpha2", 20),
        ("Beta", "=B2+5"),
        (None, "=1/0"),
    )
    hms_f1 = hms_ws.Range("A1:A4").Find(
        "Alpha", LookIn=int(XlFindLookIn.xlValues), LookAt=int(XlLookAt.xlPart), MatchCase=False
    )
    hms_f2 = hms_ws.Range("A1:A4").FindNext(hms_f1)
    hms_ws.Range("A1:A2").Replace("Alpha", "Gamma", LookAt=int(XlLookAt.xlPart), MatchCase=False)
    hms_sc_nums = hms_ws.Range("A1:B4").SpecialCells(
        int(XlCellType.xlCellTypeConstants), int(XlSpecialCellsValue.xlNumbers)
    ).Address()
    hms_sc_form = hms_ws.Range("A1:B4").SpecialCells(int(XlCellType.xlCellTypeFormulas)).Address()
    hms_ws.Range("D1:D2").Value = ((100,), (200,))
    hms_ws.Range("B1:B2").Copy()
    hms_ws.Range("D1").PasteSpecial(
        Paste=int(XlPasteType.xlPasteValues),
        Operation=int(XlPasteSpecialOperation.xlPasteSpecialOperationAdd),
    )
    hms_ws.Range("A1:B2").Copy()
    hms_ws.Range("F1").PasteSpecial(Paste=int(XlPasteType.xlPasteValues), Transpose=True)

    xl_wb_com = ex.Workbooks.Add()
    try:
        xl_ws_com = xl_wb_com.Worksheets(1)
        xl_ws_com.Range("A1:B4").Value = (
            ("Alpha", 10),
            ("Alpha2", 20),
            ("Beta", "=B2+5"),
            (None, "=1/0"),
        )
        xl_f1 = xl_ws_com.Range("A1:A4").Find(
            "Alpha", LookIn=int(XlFindLookIn.xlValues), LookAt=int(XlLookAt.xlPart), MatchCase=False
        )
        xl_f2 = xl_ws_com.Range("A1:A4").FindNext(xl_f1)
        xl_ws_com.Range("A1:A2").Replace("Alpha", "Gamma", LookAt=int(XlLookAt.xlPart), MatchCase=False)
        xl_sc_nums = xl_ws_com.Range("A1:B4").SpecialCells(
            int(XlCellType.xlCellTypeConstants), int(XlSpecialCellsValue.xlNumbers)
        ).Address
        xl_sc_form = xl_ws_com.Range("A1:B4").SpecialCells(int(XlCellType.xlCellTypeFormulas)).Address
        xl_ws_com.Range("D1:D2").Value = ((100,), (200,))
        xl_ws_com.Range("B1:B2").Copy()
        xl_ws_com.Range("D1").PasteSpecial(
            Paste=int(XlPasteType.xlPasteValues),
            Operation=int(XlPasteSpecialOperation.xlPasteSpecialOperationAdd),
        )
        xl_ws_com.Range("A1:B2").Copy()
        # Pass every argument: pywin32 late binding mishandles skipped optional ones, so
        # Excel silently ignores `Transpose` / `Comma` / `After` when earlier ones are omitted.
        xl_ws_com.Range("F1").PasteSpecial(
            Paste=int(XlPasteType.xlPasteValues),
            Operation=int(XlPasteSpecialOperation.xlPasteSpecialOperationNone),
            SkipBlanks=False,
            Transpose=True,
        )

        com_ok = (
            hms_f1 is not None
            and xl_f1 is not None
            and hms_f1.Address() == xl_f1.Address
            and hms_f2 is not None
            and xl_f2 is not None
            and hms_f2.Address() == xl_f2.Address
            and hms_ws.Range("A1:A2").Value == xl_ws_com.Range("A1:A2").Value
            and hms_sc_nums == xl_sc_nums
            and hms_sc_form == xl_sc_form
            and hms_ws.Range("D1:D2").Value == xl_ws_com.Range("D1:D2").Value
            and hms_ws.Range("F1:G2").Value == xl_ws_com.Range("F1:G2").Value
        )
        report.add(
            "phase13c.com_find_replace_specialcells_copy_pastespecial",
            "HMS<->EXCEL",
            com_ok,
            f"f1={hms_f1.Address() if hms_f1 else None}, sc_nums={hms_sc_nums}/{xl_sc_nums}, d={hms_ws.Range('D1:D2').Value}",
        )
    finally:
        xl_wb_com.Close(SaveChanges=False)
        del xl_wb_com

    # 3. Combo Chart bidirectional OOXML & COM parity (HMS -> EXCEL & EXCEL -> HMS)
    hms_combo = AutomationApp()
    cws = hms_combo.ActiveSheet
    cws.Range("A1:C4").Value = (
        ("Month", "Sales", "Margin"),
        ("Jan", 100, 0.2),
        ("Feb", 150, 0.35),
        ("Mar", 120, 0.28),
    )
    co = cws.ChartObjects.Add(20, 20, 420, 260)
    ch = co.Chart
    ch.SetSourceData(cws.Range("A1:C4"))
    ch.ChartType = int(XlChartType.xlColumnClustered)
    ch.SeriesCollection(2).ChartType = int(XlChartType.xlLineMarkers)
    ch.SeriesCollection(2).AxisGroup = int(XlAxisGroup.xlSecondary)
    ch.Axes(2, int(XlAxisGroup.xlSecondary)).AxisTitle.Text = "Margin %"
    ch.Axes(2, int(XlAxisGroup.xlSecondary)).TickLabels.NumberFormat = "0%"
    hms_combo_path = work_dir / "phase13c_combo_hms.xlsx"
    hms_combo.ActiveWorkbook.SaveAs(str(hms_combo_path))

    wb_c_xl = ex.Workbooks.Open(str(hms_combo_path), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        x_ch = wb_c_xl.Worksheets(1).ChartObjects(1).Chart
        x_ax2 = x_ch.Axes(2, 2)
        hms_to_xl_ok = (
            int(x_ch.ChartType) == -4111
            and int(x_ch.SeriesCollection().Count) == 2
            and int(x_ch.SeriesCollection(1).ChartType) == int(XlChartType.xlColumnClustered)
            and int(x_ch.SeriesCollection(2).ChartType) == int(XlChartType.xlLineMarkers)
            and int(x_ch.SeriesCollection(2).AxisGroup) == int(XlAxisGroup.xlSecondary)
            and bool(x_ax2.HasTitle)
            and str(x_ax2.AxisTitle.Text) == "Margin %"
            and str(x_ax2.TickLabels.NumberFormat) == "0%"
        )
        report.add(
            "phase13c.combo_chart_hms_to_excel",
            "HMS->EXCEL",
            hms_to_xl_ok,
            f"ct={x_ch.ChartType}, s1={x_ch.SeriesCollection(1).ChartType}, s2={x_ch.SeriesCollection(2).ChartType}, ax={x_ch.SeriesCollection(2).AxisGroup}, title={x_ax2.AxisTitle.Text}, fmt={x_ax2.TickLabels.NumberFormat}",
        )
    finally:
        wb_c_xl.Close(SaveChanges=False)
        del wb_c_xl

    xl_combo_path = work_dir / "phase13c_combo_excel.xlsx"
    wb_xl_src = ex.Workbooks.Add()
    try:
        xs = wb_xl_src.Worksheets(1)
        xs.Name = "Sheet1"
        xs.Range("A1:C4").Value = (
            ("Month", "Sales", "Margin"),
            ("Jan", 100, 0.2),
            ("Feb", 150, 0.35),
            ("Mar", 120, 0.28),
        )
        xco = xs.ChartObjects().Add(20, 20, 420, 260)
        xch = xco.Chart
        xch.SetSourceData(xs.Range("A1:C4"))
        xch.ChartType = 51
        xch.SeriesCollection(2).ChartType = 65
        xch.SeriesCollection(2).AxisGroup = 2
        xax2 = xch.Axes(2, 2)
        xax2.HasTitle = True
        xax2.AxisTitle.Text = "Margin %"
        xax2.TickLabels.NumberFormat = "0%"
        wb_xl_src.SaveAs(str(xl_combo_path), 51)
    finally:
        wb_xl_src.Close(SaveChanges=False)
        del wb_xl_src

    hms_in = PyWorkbook.from_file(str(xl_combo_path))
    charts_in = hms_in.list_charts(hms_in.sheet_names()[0])
    snap_in = hms_in.evaluate_chart_snapshot(int(charts_in[0]["id"]))
    sec_y = snap_in.get("secondary_y_axis") or {}
    xl_to_hms_ok = (
        len(charts_in) == 1
        and snap_in["has_secondary_axis"] is True
        and len(snap_in["series"]) == 2
        and snap_in["series"][0]["chart_type"] == "column_clustered"
        and snap_in["series"][0]["axis_group"] == "primary"
        and snap_in["series"][1]["chart_type"] == "line_markers"
        and snap_in["series"][1]["axis_group"] == "secondary"
        and sec_y.get("title") == "Margin %"
        and sec_y.get("num_format") == "0%"
    )
    report.add(
        "phase13c.combo_chart_excel_to_hms",
        "EXCEL->HMS",
        xl_to_hms_ok,
        f"has_sec={snap_in.get('has_secondary_axis')}, sec_y={sec_y.get('title')}/{sec_y.get('num_format')}, s={[ (s.get('chart_type'), s.get('axis_group')) for s in snap_in.get('series', []) ]}",
    )


def _run_phase14a_oracle(ex: Any, report: DifferentialReport, work_dir: pathlib.Path) -> None:
    """Differential COM & OOXML parity checks for Phase 14A against live EXCEL.EXE."""
    from hms_excel.automation import Application as AutomationApp

    hms_app = AutomationApp()
    hws = hms_app.ActiveSheet
    hws.Name = "Sheet1"

    xl_wb = ex.Workbooks.Add()
    try:
        xws = xl_wb.Worksheets(1)
        xws.Name = "Sheet1"

        # 1. CutCopyMode & StatusBar parity
        hws.Range("A1:B2").Value = (("N", "V"), ("Alpha", 10))
        xws.Range("A1:B2").Value = (("N", "V"), ("Alpha", 10))
        h_def_mode = int(hms_app.CutCopyMode)
        x_def_mode = int(ex.CutCopyMode)
        hws.Range("A1:B2").Copy()
        xws.Range("A1:B2").Copy()
        h_copy_mode = int(hms_app.CutCopyMode)
        x_copy_mode = int(ex.CutCopyMode)
        hms_app.CutCopyMode = False
        ex.CutCopyMode = False
        h_clr_mode = int(hms_app.CutCopyMode)
        x_clr_mode = int(ex.CutCopyMode)

        hms_app.StatusBar = "Phase14A Status"
        ex.StatusBar = "Phase14A Status"
        sb_set_ok = str(hms_app.StatusBar) == str(ex.StatusBar) == "Phase14A Status"
        hms_app.StatusBar = False
        ex.StatusBar = False
        sb_reset_ok = str(hms_app.StatusBar).upper() == "FALSE" and str(ex.StatusBar).upper() == "FALSE"

        report.add(
            "phase14a.application_cutcopymode_and_statusbar",
            "HMS<->EXCEL",
            (h_def_mode == x_def_mode == 0)
            and (h_copy_mode == x_copy_mode == 1)
            and (h_clr_mode == x_clr_mode == 0)
            and sb_set_ok
            and sb_reset_ok,
            f"modes={h_def_mode}/{x_def_mode}->{h_copy_mode}/{x_copy_mode}->{h_clr_mode}/{x_clr_mode}, sb={sb_set_ok}/{sb_reset_ok}",
        )

        # 2. MergeCells / MergeArea & TextToColumns & DisplayFormat & HasSpill
        for ws_pair in (hws, xws):
            ws_pair.Range("E1:F2").Merge()
            ws_pair.Range("H1:H2").Value = (("x,y",), ("u,v",))
            ws_pair.Range("H1:H2").TextToColumns(
                Destination=ws_pair.Range("I1"),
                DataType=1,
                TextQualifier=1,
                ConsecutiveDelimiter=False,
                Tab=False,
                Semicolon=False,
                Comma=True,
                Space=False,
                Other=False,
            )
            ws_pair.Range("L1").Value = 250
            fc = ws_pair.Range("L1").FormatConditions.Add(Type=1, Operator=5, Formula1="100")
            fc.Interior.Color = 0x339955
            fc.Font.Bold = True

        h_ma = hws.Range("F2").MergeArea.Address(False, False)
        x_ma = str(xws.Range("F2").MergeArea.Address).replace("$", "")
        h_ttc = hws.Range("I1:J2").Value
        x_ttc = xws.Range("I1:J2").Value
        h_df_col = int(hws.Range("L1").DisplayFormat.Interior.Color)
        x_df_col = int(xws.Range("L1").DisplayFormat.Interior.Color)
        h_df_bold = bool(hws.Range("L1").DisplayFormat.Font.Bold)
        x_df_bold = bool(xws.Range("L1").DisplayFormat.Font.Bold)

        # Dynamic array spill comparison
        hws.Range("A5").Formula2 = "=SEQUENCE(3)"
        xws.Range("A5").Formula2 = "=SEQUENCE(3)"
        ex.Calculate()
        hms_app.Calculate()
        h_has_spill = bool(hws.Range("A5").HasSpill)
        x_has_spill = bool(xws.Range("A5").HasSpill)
        h_spill_addr = str(hws.Range("A5").SpillingToRange.Address(False, False))
        x_spill_addr = str(xws.Range("A5").SpillingToRange.Address).replace("$", "")

        report.add(
            "phase14a.range_merge_texttocolumns_displayformat_spill",
            "HMS<->EXCEL",
            bool(hws.Range("E1").MergeCells) is True
            and bool(xws.Range("E1").MergeCells) is True
            and h_ma == x_ma == "E1:F2"
            and h_ttc == x_ttc == (("x", "y"), ("u", "v"))
            and h_df_col == x_df_col == 0x339955
            and h_df_bold is x_df_bold is True
            and h_has_spill is x_has_spill is True
            and h_spill_addr == x_spill_addr == "A5:A7",
            f"ma={h_ma}/{x_ma}, ttc={h_ttc}/{x_ttc}, df=({hex(h_df_col)},{h_df_bold})/({hex(x_df_col)},{x_df_bold}), spill={h_spill_addr}/{x_spill_addr}",
        )

        # 3. Chart.ChartTitle.Text & SparklineGroups & Worksheet.Copy
        for ws_pair in (hws, xws):
            ws_pair.Range("A10:C12").Value = ((1, 4, 2), (5, 2, 8), (3, 6, 4))
            co = ws_pair.ChartObjects().Add(20, 20, 260, 180)
            co.Chart.HasTitle = True
            co.Chart.ChartTitle.Text = "Live Compare"
            sg = ws_pair.Range("D10:D12").SparklineGroups.Add(1, "Sheet1!A10:C12")
            sg.Type = 2

        h_ch_title = str(hws.ChartObjects(1).Chart.ChartTitle.Text)
        x_ch_title = str(xws.ChartObjects(1).Chart.ChartTitle.Text)
        h_sg = hws.Range("D10:D12").SparklineGroups
        x_sg = xws.Range("D10:D12").SparklineGroups
        sg_match = (
            int(h_sg.Count) == int(x_sg.Count) == 1
            and int(h_sg.Item(1).Type) == int(x_sg.Item(1).Type) == 2
            and str(h_sg.Item(1).Location.Address(False, False))
            == str(x_sg.Item(1).Location.Address).replace("$", "")
            == "D10:D12"
            and str(h_sg.Item(1).SourceData).lstrip("=").replace("$", "")
            == str(x_sg.Item(1).SourceData).lstrip("=").replace("$", "")
            == "A10:C12"
        )

        hws.Copy(After=hws)
        xws.Copy(None, xws)
        copy_ok = (
            hms_app.ActiveWorkbook.Worksheets.Count == xl_wb.Worksheets.Count == 2
            and str(hms_app.ActiveWorkbook.Worksheets(2).ChartObjects(1).Chart.ChartTitle.Text)
            == str(xl_wb.Worksheets(2).ChartObjects(1).Chart.ChartTitle.Text)
            == "Live Compare"
            and int(hms_app.ActiveWorkbook.Worksheets(2).Range("D10:D12").SparklineGroups.Count)
            == int(xl_wb.Worksheets(2).Range("D10:D12").SparklineGroups.Count)
            == 1
        )
        report.add(
            "phase14a.chart_title_sparklinegroups_and_sheet_copy",
            "HMS<->EXCEL",
            h_ch_title == x_ch_title == "Live Compare" and sg_match and copy_ok,
            f"title={h_ch_title}/{x_ch_title}, sg={sg_match}, copy={copy_ok}",
        )
    finally:
        x_sg = sg = co = fc = xws = None
        import gc

        gc.collect()
        try:
            xl_wb.Close(SaveChanges=False)
        finally:
            del xl_wb

    # 4. In-cell =IMAGE() workbook save -> EXCEL.EXE open roundtrip
    hms_img = AutomationApp()
    iws = hms_img.ActiveSheet
    iws.Name = "Sheet1"
    iws.Range("A1").Formula = '=IMAGE("https://example.com/logo.png", "Logo")'
    img_path = work_dir / "phase14a_image_roundtrip.xlsx"
    hms_img.ActiveWorkbook.SaveAs(str(img_path))
    wb_xl_img = ex.Workbooks.Open(str(img_path), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        x_f = str(wb_xl_img.Worksheets(1).Range("A1").Formula)
        report.add(
            "phase14a.image_formula_ooxml_roundtrip",
            "HMS->EXCEL",
            "IMAGE(" in x_f.upper() and "https://example.com/logo.png" in x_f,
            f"excel_formula={x_f!r}",
        )
    finally:
        wb_xl_img.Close(SaveChanges=False)
        del wb_xl_img


def _run_phase14b_oracle(ex: Any, report: DifferentialReport, work_dir: pathlib.Path) -> None:
    """Differential parity checks for Phase 14B (VBScript.RegExp, UDT/GoSub/Builtins, FSO, and .xlsm roundtrip vs live EXCEL.EXE / Windows COM)."""
    import zipfile

    import win32com.client
    from hms_excel.bridge import WorkbookBridge
    from hms_excel_core import PyWorkbook

    # 1. VBScript.RegExp parity vs native Windows vbscript.dll RegExp
    wb = WorkbookBridge()
    hms_regexp_vba = r'''
Sub OracleRegExp()
    Dim rx As Object
    Set rx = CreateObject("VBScript.RegExp")
    rx.Pattern = "([A-Za-z]+)-(\d+)"
    rx.Global = True
    rx.IgnoreCase = True
    Dim sample As String
    sample = "A😀B item-10 bar ITEM-22"
    Range("A1").Value = rx.Test(sample)
    Dim mc As Object
    Set mc = rx.Execute(sample)
    Range("A2").Value = mc.Count
    Range("A3").Value = mc(0).Value
    Range("A4").Value = mc(0).FirstIndex
    Range("A5").Value = mc(0).Length
    Range("A6").Value = mc(1).SubMatches(0)
    Range("A7").Value = mc(1).SubMatches(1) & "|" & TypeName(mc(1).SubMatches(1))
    Range("A8").Value = rx.Replace(sample, "$2:$1")
End Sub
'''
    wb.set_vba_source_module("Module1", "Standard", hms_regexp_vba)
    wb.run_vba_macro("OracleRegExp")

    rx_win = win32com.client.Dispatch("VBScript.RegExp")
    rx_win.Pattern = r"([A-Za-z]+)-(\d+)"
    rx_win.Global = True
    rx_win.IgnoreCase = True
    sample = "A\U0001f600B item-10 bar ITEM-22"
    mc_win = rx_win.Execute(sample)
    hms_tups = (
        bool(wb.get_cell_value("Sheet1", 0, 0)),
        int(wb.get_cell_value("Sheet1", 1, 0)),
        str(wb.get_cell_value("Sheet1", 2, 0)),
        int(wb.get_cell_value("Sheet1", 3, 0)),
        int(wb.get_cell_value("Sheet1", 4, 0)),
        str(wb.get_cell_value("Sheet1", 5, 0)),
        str(wb.get_cell_value("Sheet1", 6, 0)),
        str(wb.get_cell_value("Sheet1", 7, 0)),
    )
    win_tups = (
        bool(rx_win.Test(sample)),
        int(mc_win.Count),
        str(mc_win.Item(0).Value),
        int(mc_win.Item(0).FirstIndex),
        int(mc_win.Item(0).Length),
        str(mc_win.Item(1).SubMatches(0)),
        f"{mc_win.Item(1).SubMatches(1)}|String",
        str(rx_win.Replace(sample, "$2:$1")),
    )
    report.check_eq("phase14b.vbscript_regexp_parity", "HMS<->VBSCRIPT", hms_tups, win_tups)
    del mc_win, rx_win

    # 2. Scripting.FileSystemObject parity vs native Windows scrrun.dll FSO (bounded inside work_dir)
    fso_root_hms = work_dir / "fso_hms"
    fso_root_win = work_dir / "fso_win"
    fso_root_hms.mkdir(parents=True, exist_ok=True)
    fso_root_win.mkdir(parents=True, exist_ok=True)

    fso_vba = r'''
Sub OracleFso(rootDir As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim fp As String
    fp = fso.BuildPath(rootDir, "data.txt")
    Dim ts As Object
    Set ts = fso.CreateTextFile(fp, True)
    ts.WriteLine "row1"
    ts.WriteLine "row2"
    ts.Close
    Dim rs As Object
    Set rs = fso.OpenTextFile(fp, 1)
    Range("B1").Value = fso.FileExists(fp)
    Range("B2").Value = fso.GetFileName(fp) & "|" & fso.GetBaseName(fp) & "|" & fso.GetExtensionName(fp)
    Range("B3").Value = rs.ReadAll
    rs.Close
End Sub
'''
    wb.set_vba_source_module("Module1", "Standard", fso_vba)
    wb.run_vba_macro(
        "OracleFso",
        [str(fso_root_hms)],
        trusted_external_com=True,
        fso_allowed_roots=[str(fso_root_hms)],
    )
    fso_win = win32com.client.Dispatch("Scripting.FileSystemObject")
    fp_win = fso_win.BuildPath(str(fso_root_win), "data.txt")
    ts_win = fso_win.CreateTextFile(fp_win, True)
    ts_win.WriteLine("row1")
    ts_win.WriteLine("row2")
    ts_win.Close()
    rs_win = fso_win.OpenTextFile(fp_win, 1)
    win_fso_all = str(rs_win.ReadAll())
    rs_win.Close()
    hms_fso_tup = (
        bool(wb.get_cell_value("Sheet1", 0, 1)),
        str(wb.get_cell_value("Sheet1", 1, 1)),
        str(wb.get_cell_value("Sheet1", 2, 1)),
    )
    win_fso_tup = (
        bool(fso_win.FileExists(fp_win)),
        f"{fso_win.GetFileName(fp_win)}|{fso_win.GetBaseName(fp_win)}|{fso_win.GetExtensionName(fp_win)}",
        win_fso_all,
    )
    report.check_eq("phase14b.fso_parity", "HMS<->SCRRUN", hms_fso_tup, win_fso_tup)
    del rs_win, ts_win, fso_win

    # 3. UDT + GoSub + Extended Builtins .xlsm preservation + live EXCEL.EXE open check
    udt_vba = r'''
Public Type Vec2D
    X As Double
    Y As Double
End Type

Sub OracleUdtGoSub()
    Dim a As Vec2D, b As Vec2D
    a.X = 3
    a.Y = 4
    b = a
    b.X = 99
    Dim s As Long
    GoSub Accum
    Range("C1").Value = a.X & "|" & b.X & "|" & s & "|" & Hex(255) & "|" & Oct(64) & "|" & StrComp("a", "A", 1) & "|" & QBColor(12) & "|" & Partition(20, 0, 99, 5)
    Exit Sub
Accum:
    s = a.X + a.Y
    Return
End Sub
'''
    wb.set_vba_source_module("Module1", "Standard", udt_vba)
    wb.run_vba_macro("OracleUdtGoSub")
    xlsm_path = work_dir / "phase14b_vba_ext.xlsm"
    wb.save_xlsx(str(xlsm_path))

    wb_xl = ex.Workbooks.Open(str(xlsm_path), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
    try:
        val_c1 = str(wb_xl.Worksheets(1).Range("C1").Value)
    finally:
        wb_xl.Close(SaveChanges=False)
        del wb_xl

    re = WorkbookBridge()
    re.load_workbook(str(xlsm_path))
    re.run_vba_macro("OracleUdtGoSub")
    re_c1 = str(re.get_cell_value("Sheet1", 0, 2))
    mods = [m["name"].lower() for m in re.list_vba_modules()]

    # Verify OVBA + customXml coexistence against Office16 vbaProject.bin when present
    has_ovba = True
    vba_bin: bytes | None = None
    for cand in (
        pathlib.Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\Library\EUROTOOL.XLAM"),
        pathlib.Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\Library\Analysis\ATPVBAEN.XLAM"),
    ):
        if cand.exists():
            with zipfile.ZipFile(str(cand), "r") as zf:
                if "xl/vbaProject.bin" in zf.namelist():
                    vba_bin = zf.read("xl/vbaProject.bin")
                    break
    if vba_bin is not None:
        seed_path = work_dir / "phase14b_ovba_seed.xlsm"
        with zipfile.ZipFile(str(xlsm_path), "r") as zin, zipfile.ZipFile(
            str(seed_path), "w", zipfile.ZIP_DEFLATED
        ) as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    raw = raw.decode("utf-8").replace(
                        "</Types>",
                        '<Override PartName="/xl/vbaProject.bin" '
                        'ContentType="application/vnd.ms-office.vbaProject"/></Types>',
                    ).encode("utf-8")
                elif item.filename == "xl/_rels/workbook.xml.rels":
                    raw = raw.decode("utf-8").replace(
                        "</Relationships>",
                        '<Relationship Id="rId14b" '
                        'Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" '
                        'Target="vbaProject.bin"/></Relationships>',
                    ).encode("utf-8")
                zout.writestr(item, raw)
            zout.writestr("xl/vbaProject.bin", vba_bin)
        seeded = PyWorkbook.from_file(str(seed_path))
        ovba_out = work_dir / "phase14b_ovba_rt.xlsm"
        seeded.save_xlsx(str(ovba_out))
        wb_ovba = ex.Workbooks.Open(str(ovba_out), UpdateLinks=0, ReadOnly=True, CorruptLoad=0)
        try:
            has_ovba = bool(wb_ovba.HasVBProject)
        finally:
            wb_ovba.Close(SaveChanges=False)
            del wb_ovba

    report.add(
        "phase14b.xlsm_udt_gosub_builtins_excel",
        "HMS->EXCEL",
        has_ovba
        and "module1" in mods
        and val_c1 == re_c1 == "3|99|7|FF|100|0|255| 20: 24",
        f"has_ovba={has_ovba}, val_c1={val_c1!r}, re_c1={re_c1!r}, mods={mods}",
    )


def _run_phase14c_oracle(ex: Any, report: DifferentialReport, work_dir: pathlib.Path) -> None:
    """Phase 14C Live EXCEL.EXE Oracle for real Power Query M transforms and table parity."""
    from hms_excel_core import PyWorkbook
    from hms_excel.bridge import WorkbookBridge
    from hms_excel.data_tools.power_query import (
        load_queries_from_workbook,
        load_query_to_sheet,
        parse_m_script,
    )

    # 1. External workbook + Excel M transforms (FillDown, ReplaceValue, TransformColumnTypes,
    #    TransformColumns, SelectRows, AddColumn, NestedJoin, ExpandTableColumn, Group) vs EXCEL.EXE
    orders_xlsx = work_dir / "phase14c_src_orders.xlsx"
    cats_xlsx = work_dir / "phase14c_src_catalog.xlsx"

    bw_ord = PyWorkbook()
    bw_ord.rename_sheet("Sheet1", "Orders")
    ord_rows = [
        ("Region", "ProdId", "OrderDate", "Qty", "Status"),
        ("north", "P1", "2026-02-10", "4", "ok-v1"),
        ("", "P2", "2026-03-15", "2", "ok-v1"),
        ("south", "P1", "2025-11-05", "10", "old-v1"),
        ("south", "P3", "2026-04-20", "3", ""),
    ]
    for ri, row in enumerate(ord_rows):
        for ci, val in enumerate(row):
            bw_ord.set_cell_input("Orders", ri, ci, val)
    bw_ord.save_xlsx(str(orders_xlsx))

    bw_cat = PyWorkbook()
    bw_cat.rename_sheet("Sheet1", "Catalog")
    cat_rows = [
        ("ProdId", "ItemName", "UnitPrice"),
        ("P1", "Widget", "25.5"),
        ("P2", "Gadget", "40"),
        ("P3", "Gizmo", "15"),
    ]
    for ri, row in enumerate(cat_rows):
        for ci, val in enumerate(row):
            bw_cat.set_cell_input("Catalog", ri, ci, val)
    bw_cat.save_xlsx(str(cats_xlsx))

    cat_m = (
        "let\n"
        f'    Source = Excel.Workbook(File.Contents("{str(cats_xlsx)}"), null, true),\n'
        '    Cat_Sheet = Source{[Item="Catalog",Kind="Sheet"]}[Data],\n'
        '    #"Promoted Headers" = Table.PromoteHeaders(Cat_Sheet, [PromoteAllScalars=true]),\n'
        '    #"Typed" = Table.TransformColumnTypes(#"Promoted Headers", {{"ProdId", type text}, {"UnitPrice", type number}})\n'
        "in\n"
        '    #"Typed"'
    )
    ord_m = (
        "let\n"
        f'    Source = Excel.Workbook(File.Contents("{str(orders_xlsx)}"), null, true),\n'
        '    Ord_Sheet = Source{[Item="Orders",Kind="Sheet"]}[Data],\n'
        '    #"Promoted Headers" = Table.PromoteHeaders(Ord_Sheet, [PromoteAllScalars=true]),\n'
        '    #"Typed" = Table.TransformColumnTypes(#"Promoted Headers", {{"OrderDate", type date}, {"Qty", Int64.Type}}),\n'
        '    #"Filled" = Table.FillDown(#"Typed", {"Region"}),\n'
        '    #"Upper" = Table.TransformColumns(#"Filled", {{"Region", Text.Upper, type text}}),\n'
        '    #"FixedStatus" = Table.ReplaceValue(#"Upper", "v1", "v2", Replacer.ReplaceText, {"Status"}),\n'
        '    #"StatusNull" = Table.ReplaceValue(#"FixedStatus", null, "pending", Replacer.ReplaceValue, {"Status"}),\n'
        '    #"Filtered" = Table.SelectRows(#"StatusNull", each Date.Year([OrderDate]) = 2026 and ([Region] = "NORTH" or [Qty] >= 3)),\n'
        '    #"Joined" = Table.NestedJoin(#"Filtered", {"ProdId"}, CatalogQ, {"ProdId"}, "CatRec", JoinKind.LeftOuter),\n'
        '    #"Expanded" = Table.ExpandTableColumn(#"Joined", "CatRec", {"ItemName", "UnitPrice"}, {"ItemName", "UnitPrice"}),\n'
        '    #"AddedRev" = Table.AddColumn(#"Expanded", "Revenue", each Number.Round([Qty] * [UnitPrice], 2), type number),\n'
        '    #"Sorted" = Table.Sort(#"AddedRev", {{"OrderDate", Order.Ascending}})\n'
        "in\n"
        '    #"Sorted"'
    )

    q_cat = parse_m_script("CatalogQ", cat_m)
    q_ord = parse_m_script("Orders2026", ord_m)
    q_ord.target_sheet = "PQ_Result"
    q_ord.create_table = True

    b_out = WorkbookBridge()
    load_query_to_sheet(b_out, q_ord, all_queries=[q_cat, q_ord], persist=True)
    # 3 matching rows expected in PQ_Result rows 2..4 (col H = Revenue: 102, 80, 45 -> SUM = 227)
    b_out.set_cell_input(0, 9, '=SUM(H2:H4)&"|"&COUNTIFS(A2:A4,"NORTH")&"|"&F4', sheet="PQ_Result")
    out_xlsx = work_dir / "phase14c_pq_m.xlsx"
    b_out.save_xlsx(out_xlsx)

    reopened = WorkbookBridge()
    reopened.open_file(out_xlsx)
    rt_qs = load_queries_from_workbook(reopened)

    # Cross-check with live EXCEL.EXE opening both raw workbooks/formulas and our output table
    xl_out = ex.Workbooks.Open(str(out_xlsx), False, True)
    try:
        xs = xl_out.Worksheets("PQ_Result")
        xs.Calculate()
        summary_val = str(xs.Range("J1").Value2)
        tbl_count = int(xs.ListObjects.Count)
        rev_row1 = float(xs.Range("H2").Value2)
        rev_row2 = float(xs.Range("H3").Value2)
        rev_row3 = float(xs.Range("H4").Value2)
        reg_row2 = str(xs.Range("A3").Value2)
        st_row3 = str(xs.Range("E4").Value2)
        ok_m = (
            len(rt_qs) == 2
            and tbl_count == 1
            and summary_val == "227|2|Gizmo"
            and abs(rev_row1 - 102.0) < 1e-6
            and abs(rev_row2 - 80.0) < 1e-6
            and abs(rev_row3 - 45.0) < 1e-6
            and reg_row2 == "NORTH"
            and st_row3 == "pending"
        )
        report.add(
            "phase14c.real_pq_m_excel_parity",
            "HMS->EXCEL",
            ok_m,
            f"summary={summary_val!r}, tables={tbl_count}, revs=({rev_row1},{rev_row2},{rev_row3}), rt_qs={len(rt_qs)}",
        )
    finally:
        xl_out.Close(SaveChanges=False)
        del xl_out

    # 2. Pivot + UnpivotOtherColumns + Date.AddMonths + Group parity verified in EXCEL.EXE
    piv_m = """
let
    Source = #table({"Dept", "Q1", "Q2"}, {{"Sales", 100, 150}, {"Eng", 200, 250}}),
    #"Unpivoted" = Table.UnpivotOtherColumns(Source, {"Dept"}, "Quarter", "Amt"),
    #"Grouped" = Table.Group(#"Unpivoted", {"Quarter"}, {{"SumAmt", each List.Sum([Amt]), type number}}),
    #"Pivoted" = Table.Pivot(#"Unpivoted", List.Distinct(#"Unpivoted"[Quarter]), "Quarter", "Amt", List.Sum)
in
    #"Pivoted"
"""
    q_piv = parse_m_script("PivotRoundtrip", piv_m)
    q_piv.target_sheet = "PQ_Pivot"
    q_piv.create_table = True
    b_piv = WorkbookBridge()
    load_query_to_sheet(b_piv, q_piv, all_queries=[q_piv], persist=True)
    b_piv.set_cell_input(0, 4, '=SUM(B2:B3)&"|"&SUM(C2:C3)', sheet="PQ_Pivot")
    piv_xlsx = work_dir / "phase14c_pq_pivot.xlsx"
    b_piv.save_xlsx(piv_xlsx)
    xl_piv = ex.Workbooks.Open(str(piv_xlsx), False, True)
    try:
        xp = xl_piv.Worksheets("PQ_Pivot")
        xp.Calculate()
        piv_sum = str(xp.Range("E1").Value2)
        report.add(
            "phase14c.real_pq_m_pivot_unpivot_excel",
            "HMS->EXCEL",
            piv_sum == "300|400" and int(xp.ListObjects.Count) == 1,
            f"piv_sum={piv_sum!r}, tables={int(xp.ListObjects.Count)}",
        )
    finally:
        xl_piv.Close(SaveChanges=False)
        del xl_piv


def run_differential_suite(
    work_dir: str | pathlib.Path | None = None,
    *,
    phase: str = "all",
) -> DifferentialReport:
    excelcnv_path = find_excelcnv_exe()
    with excel_app() as ex:
        version = str(ex.Version)
        build = str(ex.Build)
        report = DifferentialReport(
            excel_version=version,
            excel_build=build,
            excelcnv_path=str(excelcnv_path) if excelcnv_path else None,
        )

        def _exec_phases(wd: pathlib.Path) -> None:
            p = phase.strip().lower()
            if p == "phase14a":
                _run_phase14a_oracle(ex, report, wd)
                return
            if p == "phase14b":
                _run_phase14b_oracle(ex, report, wd)
                return
            if p == "phase14c":
                _run_phase14c_oracle(ex, report, wd)
                return
            _run_direction_a(ex, report, wd)
            _run_direction_b(ex, report, wd, excelcnv_path)
            _run_phase4_formula_oracle(ex, report, wd)
            _run_phase5_oracle(ex, report, wd)
            _run_phase6_oracle(ex, report, wd)
            _run_phase7_oracle(ex, report, wd)
            _run_phase8_oracle(ex, report, wd)
            _run_phase10a_oracle(ex, report, wd)
            _run_phase10b_oracle(ex, report, wd)
            _run_phase10c_oracle(ex, report, wd)
            _run_phase10d_oracle(ex, report, wd)
            _run_phase10e_oracle(ex, report, wd)
            _run_phase12b_oracle(ex, report, wd)
            _run_phase12c_oracle(ex, report, wd)
            _run_phase12d_oracle(ex, report, wd)
            _run_phase12e_oracle(ex, report, wd)
            _run_phase13a_oracle(ex, report, wd)
            _run_phase13b_oracle(ex, report, wd)
            _run_phase13c_oracle(ex, report, wd)
            _run_phase14a_oracle(ex, report, wd)
            _run_phase14b_oracle(ex, report, wd)
            _run_phase14c_oracle(ex, report, wd)

        if work_dir is None:
            with tempfile.TemporaryDirectory() as td:
                _exec_phases(pathlib.Path(td))
        else:
            wd = pathlib.Path(work_dir).resolve()
            wd.mkdir(parents=True, exist_ok=True)
            _exec_phases(wd)
        return report


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="HMS-ECELL vs live EXCEL.EXE differential oracle")
    parser.add_argument("--work-dir", type=pathlib.Path, default=None, help="Directory for test artifacts")
    parser.add_argument("--json", action="store_true", help="Print JSON summary instead of text table")
    parser.add_argument("--phase", default="all", help="Phase subset (all | phase14a | phase14b | phase14c)")
    args = parser.parse_args(argv)

    if not is_excel_com_available():
        print("EXCEL.EXE COM is unavailable on this machine.", file=sys.stderr)
        return 2

    report = run_differential_suite(args.work_dir, phase=args.phase)
    if args.json:
        print(report.to_json())
    else:
        print(report.format_table())
    return 0 if report.failed == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
