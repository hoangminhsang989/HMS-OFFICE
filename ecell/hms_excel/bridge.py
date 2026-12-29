"""Qt bridge wrapping ``hms_excel_core.PyWorkbook`` with Excel selection & signals."""

from __future__ import annotations

from collections.abc import Callable, Iterator
from contextlib import contextmanager
import functools
import json
import math
import os
from pathlib import Path
import re
from typing import Any
import uuid

from PySide6.QtCore import QObject, Signal

from hms_excel.i18n import tr
from hms_excel.ui import user_entry
from hms_excel_core import MAX_COLS, MAX_ROWS, PyWorkbook, VbaSecurityError, shift_formula as core_shift_formula

EXCEL_ERRORS: frozenset[str] = frozenset(
    {
        "#NULL!",
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#N/A",
        "#SPILL!",
        "#CALC!",
    }
)

_A1_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")
_CAMERA_PLACEHOLDER_PNG = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
    b"\x08\x06\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\nIDATx\x9cc\x00"
    b"\x01\x00\x00\x05\x00\x01\r\n-\xb4\x00\x00\x00\x00IEND\xaeB`\x82"
)
_DEFINED_NAME_RE = re.compile(r"^[A-Za-z_\\][A-Za-z0-9_.]{0,254}$")
_A1_LIKE_RE = re.compile(r"^[A-Za-z]{1,4}[0-9]+$")
_R1C1_LIKE_RE = re.compile(r"^[Rr](?:[0-9]+)?[Cc](?:[0-9]+)?$")
_RESERVED_DEFINED_NAMES = frozenset({"c", "r", "true", "false"})


class VbaEventCancelledError(PermissionError):
    """Raised when ``Workbook_BeforeSave`` sets ``Cancel = True``."""


def quote_sheet_name(sheet_name: str) -> str:
    """Format a worksheet name for use before ``!`` in Excel formula references."""
    if (
        re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", sheet_name)
        and sheet_name.lower() not in _RESERVED_DEFINED_NAMES
        and not _A1_LIKE_RE.fullmatch(sheet_name)
        and not _R1C1_LIKE_RE.fullmatch(sheet_name)
    ):
        return sheet_name
    return "'" + sheet_name.replace("'", "''") + "'"


def is_valid_defined_name(name: str) -> bool:
    """Return True if ``name`` is a legal Excel DefinedName (excluding A1/R1C1-like refs)."""
    cand = name.strip()
    if not _DEFINED_NAME_RE.fullmatch(cand):
        return False
    if cand.lower() in _RESERVED_DEFINED_NAMES:
        return False
    if _A1_LIKE_RE.fullmatch(cand) or _R1C1_LIKE_RE.fullmatch(cand):
        return False
    return True


def col_to_letters(col: int) -> str:
    """Convert 0-based column index ``0..16383`` to Excel column letters ``A..XFD``."""
    if col < 0 or col >= MAX_COLS:
        raise ValueError(f"Column index out of bounds: {col}")
    n = col + 1
    chars: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        chars.append(chr(ord("A") + rem))
    return "".join(reversed(chars))


def letters_to_col(letters: str) -> int:
    """Convert Excel column letters ``A..XFD`` (case-insensitive) to 0-based index."""
    cleaned = letters.strip().upper()
    if not cleaned or len(cleaned) > 3 or not cleaned.isalpha():
        raise ValueError(f"Invalid Excel column letters: {letters!r}")
    col_1based = 0
    for ch in cleaned:
        if not ("A" <= ch <= "Z"):
            raise ValueError(f"Invalid Excel column letters: {letters!r}")
        col_1based = col_1based * 26 + (ord(ch) - ord("A")) + 1
    col = col_1based - 1
    if col < 0 or col >= MAX_COLS:
        raise ValueError(f"Column out of bounds: {letters!r}")
    return col


def coord_to_a1(row: int, col: int) -> str:
    """Convert 0-based ``(row, col)`` to uppercase A1 reference string."""
    if row < 0 or row >= MAX_ROWS:
        raise ValueError(f"Row index out of bounds: {row}")
    return f"{col_to_letters(col)}{row + 1}"


def coord_to_r1c1(row: int, col: int) -> str:
    """Convert 0-based ``(row, col)`` to 1-based R1C1 box address ``R{r+1}C{c+1}``."""
    if row < 0 or row >= MAX_ROWS:
        raise ValueError(f"Row index out of bounds: {row}")
    if col < 0 or col >= MAX_COLS:
        raise ValueError(f"Column index out of bounds: {col}")
    return f"R{row + 1}C{col + 1}"


_R1C1_COORD_RE = re.compile(
    r"^[Rr](?:\[(-?[0-9]+)\]|([1-9][0-9]*))?[Cc](?:\[(-?[0-9]+)\]|([1-9][0-9]*))?$"
)


def r1c1_to_coord(r1c1: str, *, origin: tuple[int, int] = (0, 0)) -> tuple[int, int]:
    """Parse an R1C1 coordinate (e.g. ``'R2C3'`` or ``'R[-1]C[2]'``) to 0-based ``(row, col)``."""
    cleaned = r1c1.strip()
    m = _R1C1_COORD_RE.match(cleaned)
    if not m:
        raise ValueError(f"Invalid R1C1 coordinate: {r1c1!r}")
    rel_r, abs_r, rel_c, abs_c = m.groups()
    if rel_r is not None:
        row = int(origin[0]) + int(rel_r)
    elif abs_r is not None:
        row = int(abs_r) - 1
    else:
        row = int(origin[0])
    if rel_c is not None:
        col = int(origin[1]) + int(rel_c)
    elif abs_c is not None:
        col = int(abs_c) - 1
    else:
        col = int(origin[1])
    if row < 0 or row >= MAX_ROWS or col < 0 or col >= MAX_COLS:
        raise ValueError(f"R1C1 coordinate out of bounds: {r1c1!r}")
    return row, col


def parse_r1c1_or_range(
    text: str, *, origin: tuple[int, int] = (0, 0)
) -> tuple[tuple[int, int], tuple[int, int]]:
    """Parse ``'R1C1'`` or ``'R1C1:R3C4'`` into normalized ``((r0, c0), (r1, c1))``."""
    stripped = text.strip()
    if ":" in stripped:
        left, right = stripped.split(":", 1)
        r0, c0 = r1c1_to_coord(left, origin=origin)
        r1, c1 = r1c1_to_coord(right, origin=origin)
        return (min(r0, r1), min(c0, c1)), (max(r0, r1), max(c0, c1))
    coord = r1c1_to_coord(stripped, origin=origin)
    return coord, coord


def a1_to_coord(a1: str) -> tuple[int, int]:
    """Parse an A1 reference such as ``'XFD1048576'`` into 0-based ``(row, col)``."""
    match = _A1_RE.match(a1.strip())
    if not match:
        raise ValueError(f"Invalid A1 coordinate: {a1!r}")
    col = letters_to_col(match.group(1))
    row_1based = int(match.group(2))
    if row_1based < 1 or row_1based > MAX_ROWS:
        raise ValueError(f"Row out of bounds in A1 coordinate: {a1!r}")
    return row_1based - 1, col


def parse_a1_or_range(text: str) -> tuple[tuple[int, int], tuple[int, int]]:
    """Parse ``'A1'`` or ``'A1:B3'`` into normalized ``((r0, c0), (r1, c1))``."""
    stripped = text.strip()
    if ":" in stripped:
        left, right = stripped.split(":", 1)
        r0, c0 = a1_to_coord(left)
        r1, c1 = a1_to_coord(right)
        return (min(r0, r1), min(c0, c1)), (max(r0, r1), max(c0, c1))
    coord = a1_to_coord(stripped)
    return coord, coord


def _clamp_coord(row: int, col: int) -> tuple[int, int]:
    return max(0, min(MAX_ROWS - 1, int(row))), max(0, min(MAX_COLS - 1, int(col)))


def _normalize_range(r0: int, c0: int, r1: int, c1: int) -> tuple[int, int, int, int]:
    cr0, cc0 = _clamp_coord(min(r0, r1), min(c0, c1))
    cr1, cc1 = _clamp_coord(max(r0, r1), max(c0, c1))
    return cr0, cc0, cr1, cc1


def coalesce_coords_to_ranges(
    coords: list[tuple[int, int]],
    *,
    exact_threshold: int = 1024,
) -> list[tuple[int, int, int, int]]:
    """Convert sorted ``(row, col)`` coords into selection ranges, coalescing large sets."""
    if not coords:
        return []
    if len(coords) <= exact_threshold:
        return [(r, c, r, c) for r, c in coords]

    ranges: list[tuple[int, int, int, int]] = []
    sorted_coords = sorted(set(coords))
    r_cur, c_start = sorted_coords[0]
    c_end = c_start
    for r, c in sorted_coords[1:]:
        if r == r_cur and c == c_end + 1:
            c_end = c
        else:
            ranges.append((r_cur, c_start, r_cur, c_end))
            r_cur, c_start, c_end = r, c, c
    ranges.append((r_cur, c_start, r_cur, c_end))
    return ranges


def quote_tsv_cell(text: str) -> str:
    """Quote a TSV cell according to Excel clipboard conventions."""
    if not text:
        return ""
    if any(ch in text for ch in ("\t", "\n", "\r", '"')):
        return '"' + text.replace('"', '""') + '"'
    return text


def parse_tsv(text: str) -> list[list[str]]:
    """Parse Excel TSV clipboard text, preserving quoted newlines, tabs, and quotes."""
    if not text:
        return []
    text = text.replace("\x00", "")
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    if normalized.endswith("\n"):
        normalized = normalized[:-1]
    if not normalized:
        return []

    rows: list[list[str]] = []
    cur_row: list[str] = []
    i = 0
    n = len(normalized)

    while i <= n:
        if i == n:
            cur_row.append("")
            rows.append(cur_row)
            break
        if normalized[i] == '"':
            i += 1
            buf: list[str] = []
            while i < n:
                ch = normalized[i]
                if ch == '"':
                    if i + 1 < n and normalized[i + 1] == '"':
                        buf.append('"')
                        i += 2
                    else:
                        i += 1
                        break
                else:
                    buf.append(ch)
                    i += 1
            while i < n and normalized[i] not in ("\t", "\n"):
                buf.append(normalized[i])
                i += 1
            cur_row.append("".join(buf))
        else:
            start = i
            while i < n and normalized[i] not in ("\t", "\n"):
                i += 1
            cur_row.append(normalized[start:i])

        if i < n and normalized[i] == "\t":
            i += 1
            if i == n:
                cur_row.append("")
                rows.append(cur_row)
                break
        elif i < n and normalized[i] == "\n":
            rows.append(cur_row)
            cur_row = []
            i += 1
            if i == n:
                cur_row.append("")
                rows.append(cur_row)
                break
        else:
            rows.append(cur_row)
            break

    return rows


def break_positions_to_widths(positions: list[int]) -> list[int]:
    """Convert monotonically increasing character break positions (e.g. ``[5, 10, 15]``) to column widths."""
    cleaned = sorted({int(p) for p in positions if int(p) > 0})
    if not cleaned:
        raise ValueError("Enter at least one positive break position")
    widths: list[int] = []
    prev = 0
    for pos in cleaned:
        widths.append(pos - prev)
        prev = pos
    return widths


_UNSET = object()
OOXML_SUFFIXES = (".xlsx", ".xlsm", ".xltx", ".xltm", ".xlam")


class WorkbookBridge(QObject):
    """Typed Qt signal/slot bridge over ``hms_excel_core.PyWorkbook``."""

    cell_committed = Signal(str, int, int)
    range_committed = Signal(str)
    cells_changed = Signal(str)
    selection_changed = Signal()
    sheet_changed = Signal(str)
    sheet_group_changed = Signal()
    sheet_renamed = Signal(str, str)
    sheets_modified = Signal()
    undo_state_changed = Signal(bool, bool)
    dimensions_changed = Signal(str)
    options_changed = Signal()
    style_changed = Signal(str)
    freeze_panes_changed = Signal(str)
    split_panes_changed = Signal(str)
    custom_views_changed = Signal()
    workbook_reset = Signal()
    dirty_changed = Signal(bool)
    file_path_changed = Signal(object)
    defined_names_changed = Signal()
    show_formulas_changed = Signal(bool)
    audit_arrows_changed = Signal()
    tables_changed = Signal(str)
    filters_changed = Signal(str)
    cf_rules_changed = Signal(str)
    validation_changed = Signal(str)
    outline_changed = Signal(str)
    circle_invalid_changed = Signal(bool)
    drawings_changed = Signal(str)
    comments_changed = Signal(str)
    hyperlinks_changed = Signal(str)
    charts_changed = Signal(str)
    pivots_changed = Signal(str)
    data_model_changed = Signal()
    sparklines_changed = Signal(str)
    page_setup_changed = Signal(str)
    view_mode_changed = Signal(str)
    protection_changed = Signal(str)
    macro_recording_changed = Signal(bool)
    vba_changed = Signal()
    trusted_macros_changed = Signal(bool)
    vba_event_executed = Signal(str, str)
    external_webservice_changed = Signal(bool)
    xll_addins_changed = Signal()
    track_changes_changed = Signal()
    ink_changed = Signal(str)
    read_only_changed = Signal(bool, str)
    style_range_applied = Signal(str, list, object)
    merge_op_applied = Signal(str, str, tuple)
    axis_dimension_applied = Signal(str, str, int, int, object)
    history_reverted = Signal()
    encryption_changed = Signal(object)

    # Paper of new sheets; the program sets it to A4 where that is in use
    default_paper = "letter"

    def __init__(
        self,
        workbook: PyWorkbook | None = None,
        parent: QObject | None = None,
        *,
        recent_files_path: Path | str | None = None,
    ) -> None:
        super().__init__(parent)
        self._wb = workbook if workbook is not None else self._blank_workbook()
        names = self._wb.sheet_names()
        self._active_sheet: str = names[0] if names else "Sheet1"
        self._active_cell: tuple[int, int] = (0, 0)
        self._selection_ranges: list[tuple[int, int, int, int]] = [(0, 0, 0, 0)]
        self._sheet_group: set[str] = set()
        self._in_group_edit = False
        self._sheet_view_state: dict[
            str, tuple[tuple[int, int], list[tuple[int, int, int, int]]]
        ] = {}
        self._current_file_path: str | None = None
        self._encryption_password: str | None = None
        self._is_dirty: bool = False
        self._read_only: bool = False
        self._read_only_reason: str = ""
        self._read_only_bypass_depth: int = 0
        self._preserving_view_state: bool = False
        self._undo_cursor: int | None = 0
        self._recent_files_path: Path | None = (
            Path(recent_files_path) if recent_files_path is not None else None
        )
        self._recent_files: list[str] = self._load_recent_files()
        self._last_csv_encoding: str | None = None
        self._last_csv_delimiter: str | None = None
        self._show_formulas: bool = False
        self._circle_invalid_data: bool = False
        self._trusted_macros: bool = False
        self._external_webservice_enabled: bool = False
        self._webservice_handler: Callable[[str], str | None] | None = None
        self._in_vba_event: bool = False
        self._vba_enable_events: bool = True
        self._vba_input_box_handler: Callable[[str, str, str], str | None] | None = None
        self._traced_precedent_cells: dict[str, set[tuple[int, int]]] = {}
        self._traced_dependent_cells: dict[str, set[tuple[int, int]]] = {}
        self._sheet_redo_metadata: dict[str, dict[str, Any]] = {}
        self._cell_image_cache: dict[str, bytes | None] = {}
        self._image_fetch_handler: Callable[[str], bytes | None] | None = None
        self._install_web_fetch_callback()

    @property
    def workbook(self) -> PyWorkbook:
        """Return the underlying Rust ``PyWorkbook`` instance."""
        return self._wb

    @property
    def current_file_path(self) -> str | None:
        """Return the active file path (``.xlsx``/``.xlsm``/``.csv``/``.tsv``) or ``None``."""
        return self._current_file_path

    @property
    def is_dirty(self) -> bool:
        """Return ``True`` when the workbook has unsaved modifications."""
        return self._is_dirty

    @property
    def preserving_view_state(self) -> bool:
        """Return ``True`` during ``workbook_reset`` when caller requested view preservation."""
        return self._preserving_view_state

    @staticmethod
    def looks_encrypted_file(path: str | Path | None) -> bool:
        """Return ``True`` when an OOXML workbook on disk uses Agile/Standard OLE2 encryption."""
        if not path:
            return False
        p = Path(path)
        if p.suffix.lower() not in (".xlsx", ".xlsm", ".xltx", ".xltm"):
            return False
        try:
            with p.open("rb") as fh:
                return fh.read(8) == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
        except OSError:
            return False

    @property
    def is_read_only(self) -> bool:
        """Return ``True`` when the workbook is locked Read-Only (e.g., LAN viewer)."""
        return self._read_only

    @property
    def read_only_reason(self) -> str:
        """Human-readable explanation for why edits are disabled."""
        return self._read_only_reason

    def set_read_only(self, read_only: bool, reason: str = "") -> None:
        """Toggle Read-Only guard across interactive and programmatic mutations."""
        flag = bool(read_only)
        msg = str(reason or "") if flag else ""
        changed = (flag != self._read_only) or (msg != self._read_only_reason)
        self._read_only = flag
        self._read_only_reason = msg
        if changed:
            self.read_only_changed.emit(flag, msg)

    @contextmanager
    def bypass_read_only(self) -> Iterator[None]:
        """Temporarily allow internal remote-sync or reload mutations while Read-Only."""
        self._read_only_bypass_depth += 1
        try:
            yield
        finally:
            self._read_only_bypass_depth = max(0, self._read_only_bypass_depth - 1)

    def _ensure_writable(self) -> None:
        if self._read_only and self._read_only_bypass_depth == 0:
            raise ValueError(
                self._read_only_reason
                or "Workbook is Read-Only. Request Co-Edit access or save a copy."
            )

    @property
    def recent_files(self) -> list[str]:
        """Return MRU list of opened or saved file paths."""
        return list(self._recent_files)

    @property
    def last_csv_metadata(self) -> tuple[str | None, str | None]:
        """Return ``(encoding, delimiter)`` used for the most recent CSV import."""
        return self._last_csv_encoding, self._last_csv_delimiter

    def _set_dirty(self, dirty: bool) -> None:
        flag = bool(dirty)
        if flag != self._is_dirty:
            self._is_dirty = flag
            self.dirty_changed.emit(flag)

    def _load_recent_files(self) -> list[str]:
        if self._recent_files_path is None or not self._recent_files_path.is_file():
            return []
        try:
            raw = json.loads(self._recent_files_path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return []
        if not isinstance(raw, list):
            return []
        return [str(p) for p in raw if isinstance(p, str) and p.strip()][:10]

    def _save_recent_files(self) -> None:
        if self._recent_files_path is None:
            return
        try:
            self._recent_files_path.parent.mkdir(parents=True, exist_ok=True)
            tmp = self._recent_files_path.with_suffix(".tmp")
            tmp.write_text(json.dumps(self._recent_files, indent=2), encoding="utf-8")
            os.replace(tmp, self._recent_files_path)
        except OSError:
            pass

    def _add_recent_file(self, path_str: str) -> None:
        norm_new = os.path.normcase(os.path.abspath(path_str))
        filtered = [
            p for p in self._recent_files if os.path.normcase(os.path.abspath(p)) != norm_new
        ]
        filtered.insert(0, path_str)
        self._recent_files = filtered[:10]
        self._save_recent_files()

    def _set_file_path(self, path_str: str | None, *, record_recent: bool = True) -> None:
        if path_str is not None and record_recent:
            self._add_recent_file(path_str)
        if path_str != self._current_file_path:
            self._current_file_path = path_str
            self.file_path_changed.emit(self._current_file_path)

    def _record_undoable_mutation(self) -> None:
        if self._wb.undo_group_depth() == 0:
            self._sheet_redo_metadata.clear()
            if self._undo_cursor is not None:
                if self._undo_cursor < 0:
                    self._undo_cursor = None
                else:
                    self._undo_cursor += 1
            self._set_dirty(True)

    def _record_non_undoable_mutation(self) -> None:
        self._undo_cursor = None
        self._sheet_redo_metadata.clear()
        self._set_dirty(True)

    @staticmethod
    def coord_to_a1(row: int, col: int) -> str:
        return coord_to_a1(row, col)

    @staticmethod
    def a1_to_coord(a1: str) -> tuple[int, int]:
        return a1_to_coord(a1)

    @staticmethod
    def shift_formula(formula: str, dr: int, dc: int) -> str:
        return core_shift_formula(formula, dr, dc)

    def sheet_names(self) -> list[str]:
        return self._wb.sheet_names()

    def visible_sheet_names(self) -> list[str]:
        """Return only visible worksheet names in workbook tab order."""
        return [
            s for s in self._wb.sheet_names() if self.get_sheet_visibility(s) == "visible"
        ]

    def active_sheet(self) -> str:
        return self._active_sheet

    def _find_canonical_sheet(self, name: str) -> str | None:
        target = name.lower()
        for s in self._wb.sheet_names():
            if s.lower() == target:
                return s
        return None

    def set_active_sheet(self, name: str) -> None:
        canonical = self._find_canonical_sheet(name)
        if canonical is None:
            raise ValueError(f"Sheet not found: {name}")
        if canonical == self._active_sheet:
            return
        prev_sheet = self._active_sheet
        self._sheet_view_state[self._active_sheet] = (
            self._active_cell,
            list(self._selection_ranges),
        )
        self._active_sheet = canonical
        if self._sheet_group and canonical not in self._sheet_group:
            self._sheet_group = set()
            self.sheet_group_changed.emit()
        saved = self._sheet_view_state.get(canonical)
        if saved is not None:
            self._active_cell, self._selection_ranges = saved[0], list(saved[1])
        else:
            self._active_cell = (0, 0)
            self._selection_ranges = [(0, 0, 0, 0)]
        self.sheet_changed.emit(canonical)
        self.selection_changed.emit()
        self._maybe_fire_worksheet_simple_event("Worksheet_Deactivate", prev_sheet)
        self._maybe_fire_workbook_sheet_event("Workbook_SheetDeactivate", prev_sheet)
        self._maybe_fire_worksheet_simple_event("Worksheet_Activate", canonical)
        self._maybe_fire_workbook_sheet_event("Workbook_SheetActivate", canonical)

    def _blank_workbook(self) -> PyWorkbook:
        wb = PyWorkbook()
        if self.default_paper != "letter":
            for name in wb.sheet_names():
                wb.set_page_setup(name, json.dumps({"paper_size": self.default_paper}))
            wb.clear_undo()
        return wb

    def _next_default_sheet_name(self) -> str:
        existing = {s.lower() for s in self._wb.sheet_names()}
        idx = len(existing) + 1
        while f"sheet{idx}" in existing:
            idx += 1
        return f"Sheet{idx}"

    def add_sheet(self, name: str | None = None, *, switch: bool = True) -> str:
        self._ensure_writable()
        sheet_name = name if name is not None else self._next_default_sheet_name()
        if self.default_paper == "letter":
            self._wb.add_sheet(sheet_name)
        else:
            self._wb.begin_undo_group("Add Sheet")
            try:
                self._wb.add_sheet(sheet_name)
                self._wb.set_page_setup(sheet_name, json.dumps({"paper_size": self.default_paper}))
            finally:
                self._wb.end_undo_group("Add Sheet")
        self._record_undoable_mutation()
        self._emit_undo_state()
        self.sheets_modified.emit()
        if switch:
            self.set_active_sheet(sheet_name)
        return sheet_name

    def rename_sheet(self, old_name: str, new_name: str) -> None:
        self._ensure_writable()
        old_canonical = self._find_canonical_sheet(old_name) or old_name
        self._wb.rename_sheet(old_name, new_name)
        if old_canonical in self._sheet_view_state:
            self._sheet_view_state[new_name] = self._sheet_view_state.pop(old_canonical)
        old_low, new_low = old_canonical.lower(), new_name.lower()
        if old_low in self._traced_precedent_cells:
            self._traced_precedent_cells[new_low] = self._traced_precedent_cells.pop(old_low)
        if old_low in self._traced_dependent_cells:
            self._traced_dependent_cells[new_low] = self._traced_dependent_cells.pop(old_low)
        if self._active_sheet.lower() == old_canonical.lower():
            self._active_sheet = new_name
        self._record_undoable_mutation()
        self._emit_undo_state()
        self.sheet_renamed.emit(old_canonical, new_name)
        self.sheets_modified.emit()
        self.defined_names_changed.emit()
        self._emit_charts_if_present(new_name)
        self._emit_pivots_if_present(new_name)

    def delete_sheet(self, name: str) -> None:
        self._ensure_writable()
        names_before = self._wb.sheet_names()
        target_canonical = self._find_canonical_sheet(name) or name
        had_charts = bool(self._wb.list_charts(target_canonical))
        had_sparklines = bool(self._wb.list_sparkline_groups(target_canonical))
        had_pivots = (
            bool(self._wb.list_pivot_tables(target_canonical))
            or bool(self._wb.list_pivot_slicers(target_canonical))
            or bool(self._wb.list_pivot_timelines(target_canonical))
        )
        old_pivot_sheets = self._pivot_sheet_names()
        deleted_slicers = self._wb.list_pivot_slicers(target_canonical)
        deleted_timelines = self._wb.list_pivot_timelines(target_canonical)
        affected_surviving_pivot_sheets: set[str] = set()
        for sl in deleted_slicers:
            if sl.get("selected_items") is not None:
                affected_surviving_pivot_sheets |= {
                    sh
                    for sh in self._slicer_affected_sheets(sl)
                    if sh.lower() != target_canonical.lower()
                }
        for tl in deleted_timelines:
            if tl.get("start_date") is not None or tl.get("end_date") is not None:
                affected_surviving_pivot_sheets |= {
                    sh
                    for sh in self._pivot_control_affected_sheets(tl)
                    if sh.lower() != target_canonical.lower()
                }
        idx = next(
            (i for i, s in enumerate(names_before) if s.lower() == target_canonical.lower()),
            0,
        )
        self._wb.delete_sheet(name)
        self._sheet_view_state.pop(target_canonical, None)
        self._traced_precedent_cells.pop(target_canonical.lower(), None)
        self._traced_dependent_cells.pop(target_canonical.lower(), None)
        names_after = self._wb.sheet_names()
        active_deleted = self._active_sheet.lower() == target_canonical.lower()
        if active_deleted:
            next_idx = min(idx, len(names_after) - 1)
            self._active_sheet = names_after[next_idx]
            saved = self._sheet_view_state.get(self._active_sheet)
            if saved is not None:
                self._active_cell, self._selection_ranges = saved[0], list(saved[1])
            else:
                self._active_cell = (0, 0)
                self._selection_ranges = [(0, 0, 0, 0)]
        self._record_undoable_mutation()
        self._emit_undo_state()
        self.sheets_modified.emit()
        self.defined_names_changed.emit()
        if had_charts:
            self.charts_changed.emit(target_canonical)
            self.drawings_changed.emit(target_canonical)
        if had_sparklines:
            self.sparklines_changed.emit(target_canonical)
        self._emit_charts_if_present(self._active_sheet)
        remaining_pivot_sheets = self._pivot_sheet_names()
        if had_pivots:
            affected_surviving_pivot_sheets |= old_pivot_sheets & set(names_after)
            self.pivots_changed.emit(target_canonical)
        emitted_pivots: set[str] = set()
        for sh in sorted(remaining_pivot_sheets | affected_surviving_pivot_sheets):
            if sh not in emitted_pivots:
                emitted_pivots.add(sh)
                self.pivots_changed.emit(sh)
        for sh in sorted(affected_surviving_pivot_sheets):
            self.style_changed.emit(sh)
            self.cells_changed.emit(sh)
        if active_deleted:
            self.sheet_changed.emit(self._active_sheet)
            self.selection_changed.emit()

    def active_cell(self) -> tuple[int, int]:
        return self._active_cell

    def selection_ranges(self) -> list[tuple[int, int, int, int]]:
        return list(self._selection_ranges)

    def selection_range(self) -> tuple[int, int, int, int]:
        return self._selection_ranges[-1]

    def _is_range_selectable(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        sheet: str | None = None,
    ) -> bool:
        target = sheet if sheet is not None else self._active_sheet
        nr0, nc0, nr1, nc1 = _normalize_range(r0, c0, r1, c1)
        try:
            self._wb.ensure_range_selectable(target, nr0, nc0, nr1, nc1)
            return True
        except ValueError:
            return False

    def _is_coord_selectable(self, row: int, col: int, sheet: str | None = None) -> bool:
        return self._is_range_selectable(row, col, row, col, sheet=sheet)

    def set_selection(
        self,
        active_cell: tuple[int, int],
        ranges: list[tuple[int, int, int, int]] | None = None,
    ) -> None:
        cell = _clamp_coord(active_cell[0], active_cell[1])
        if ranges:
            norm_ranges = [_normalize_range(*rng) for rng in ranges]
        else:
            norm_ranges = [(cell[0], cell[1], cell[0], cell[1])]
        if not self._is_range_selectable(
            cell[0], cell[1], cell[0], cell[1], sheet=self._active_sheet
        ):
            return
        for r0, c0, r1, c1 in norm_ranges:
            if not self._is_range_selectable(r0, c0, r1, c1, sheet=self._active_sheet):
                return
        if cell == self._active_cell and norm_ranges == self._selection_ranges:
            return
        self._active_cell = cell
        self._selection_ranges = norm_ranges
        self.selection_changed.emit()
        self._maybe_fire_worksheet_event(
            "Worksheet_SelectionChange",
            self._active_sheet,
            norm_ranges[-1],
        )

    def _resolve_cell_args(
        self,
        arg0: int | str,
        arg1: int,
        arg2: int | str | None = None,
        sheet: str | None = None,
    ) -> tuple[str, int, int, Any]:
        """Support both ``(row, col, ..., sheet=None)`` and ``(sheet, row, col, ...)``."""
        if isinstance(arg0, str):
            return arg0, int(arg1), int(arg2), None  # type: ignore[arg-type]
        target_sheet = sheet if sheet is not None else self._active_sheet
        return target_sheet, int(arg0), int(arg1), arg2

    def set_cell_input(
        self,
        row_or_sheet: int | str,
        col_or_row: int,
        raw_or_col: str | int,
        raw: str | None = None,
        *,
        sheet: str | None = None,
    ) -> None:
        if isinstance(row_or_sheet, str):
            target_sheet = row_or_sheet
            r = int(col_or_row)
            c = int(raw_or_col)
            text = "" if raw is None else str(raw)
        else:
            target_sheet = sheet if sheet is not None else self._active_sheet
            r = int(row_or_sheet)
            c = int(col_or_row)
            text = str(raw_or_col)
        prev_blocked = len(self._wb.blocked_webservice_urls())
        self._ensure_writable()
        self._wb.set_cell_input(target_sheet, r, c, text)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        if len(self._wb.blocked_webservice_urls()) > prev_blocked:
            self.external_webservice_changed.emit(self.external_webservice_enabled)
        self.cell_committed.emit(canonical, r, c)
        self.cells_changed.emit(canonical)
        if self._wb.list_tables(canonical):
            self.tables_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()
        self._maybe_fire_worksheet_event("Worksheet_Change", canonical, (r, c, r, c))

    def interpret_user_text(
        self, row: int, col: int, text: str, *, sheet: str | None = None
    ) -> user_entry.Entry:
        """Read ``text`` typed into a cell the way Excel does (dates, percent, separators)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        style = self.get_cell_style(row, col, sheet=target_sheet)
        num_format = str(style.get("num_format") or "General")
        if "@" in num_format and not text.startswith("'"):
            return user_entry.Entry(text)
        if text and text == self.get_cell_display_raw(row, col, sheet=target_sheet):
            # Entered again unchanged: keep every digit and the text of codes.
            value = self._wb.get_cell_value(target_sheet, row, col)
            raw = self.get_cell_raw(row, col, sheet=target_sheet)
            if not isinstance(value, str) and not raw.startswith("="):
                return user_entry.Entry(raw)
            if style.get("quote_prefix") and not raw.startswith("="):
                return user_entry.Entry(raw, "@", as_text=True)
        entry = user_entry.parse_user_entry(text, date_1904=self.get_date_1904())
        if "%" in num_format and entry.num_format is None and not entry.raw.startswith("="):
            percent = user_entry.parse_user_entry(f"{text.strip()}%")
            if percent.num_format is not None:
                return user_entry.Entry(percent.raw)
        if entry.num_format and not entry.as_text and num_format != "General":
            return user_entry.Entry(entry.raw)
        return entry

    def set_array_formula(
        self, r0: int, c0: int, r1: int, c1: int, formula: str, *, sheet: str | None = None
    ) -> None:
        """Enter one formula for the whole block, as Ctrl+Shift+Enter does."""
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.set_array_formula(target_sheet, int(r0), int(c0), int(r1), int(c1), str(formula))
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.range_committed.emit(canonical)
        self.cells_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()
        self._maybe_fire_worksheet_event("Worksheet_Change", canonical, (r0, c0, r1, c1))

    def array_block(
        self, row: int, col: int, *, sheet: str | None = None
    ) -> tuple[int, int, int, int] | None:
        """The cells of the Ctrl+Shift+Enter formula that ``(row, col)`` belongs to."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        block = self._wb.array_block(target_sheet, int(row), int(col))
        return None if block is None else tuple(block)

    def formula_bar_text(self, row: int, col: int) -> str:
        """The content of a cell as the formula bar shows it: array formulas stand in braces."""
        block = self.array_block(row, col)
        if block is None:
            return self.get_cell_display_raw(row, col)
        return "{" + self.get_cell_display_raw(block[0], block[1]) + "}"

    def enter_user_texts(
        self,
        edits: list[tuple[int, int, str]],
        *,
        sheet: str | None = None,
        label: str = "Edit Cell",
    ) -> None:
        """Enter texts typed or pasted by the user as one undo step."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        r1c1 = self.get_r1c1_mode()
        inputs: list[tuple[int, int, str]] = []
        as_text: list[tuple[int, int]] = []
        formats: dict[str, list[tuple[int, int]]] = {}
        used: set[tuple[int, int]] | None = None
        if len(edits) > 100:
            # Most cells of a large paste are empty and plain: only the others need their style.
            box = (
                min(e[0] for e in edits),
                min(e[1] for e in edits),
                max(e[0] for e in edits),
                max(e[1] for e in edits),
            )
            if not self.iter_row_styles(box[0], box[2], sheet=target_sheet) and not self.iter_col_styles(
                box[1], box[3], sheet=target_sheet
            ):
                used = {e[:2] for e in self.iter_styled_cells(*box, sheet=target_sheet)}
        date_1904 = self.get_date_1904()
        for r, c, text in edits:
            if not text:
                entry = user_entry.Entry(text)
            elif used is not None and (r, c) not in used:
                entry = user_entry.parse_user_entry(text, date_1904=date_1904)
            else:
                entry = self.interpret_user_text(r, c, text, sheet=target_sheet)
            inputs.append((r, c, entry.raw))
            if entry.as_text:
                as_text.append((r, c))
            elif entry.num_format:
                formats.setdefault(entry.num_format, []).append((r, c))

        def write() -> None:
            if r1c1 and any(raw.startswith("=") for _r, _c, raw in inputs):
                for r, c, raw in inputs:
                    self.set_cell_input_r1c1(r, c, raw, sheet=target_sheet)
            elif len(inputs) == 1:
                self.set_cell_input(*inputs[0], sheet=target_sheet)
            else:
                self.set_range_inputs(inputs, sheet=target_sheet)

        if not as_text and not formats:
            write()
            return
        with self.undo_group(label):
            if as_text:
                # The Text format must be there first, or the core reads a number.
                try:
                    self.apply_style_ranges(
                        coalesce_coords_to_ranges(as_text, exact_threshold=0),
                        {"num_format": "@"},
                        sheet=target_sheet,
                    )
                except ValueError:
                    marked = set(as_text)
                    inputs = [(r, c, f"'{raw}" if (r, c) in marked else raw) for r, c, raw in inputs]
            write()
            for num_format, coords in formats.items():
                try:
                    self.apply_style_ranges(
                        coalesce_coords_to_ranges(coords, exact_threshold=0),
                        {"num_format": num_format},
                        sheet=target_sheet,
                    )
                except ValueError:
                    # A protected sheet lets the value in but not its format.
                    break

    def set_cell_input_r1c1(
        self,
        row_or_sheet: int | str,
        col_or_row: int,
        raw_or_col: str | int,
        raw: str | None = None,
        *,
        sheet: str | None = None,
    ) -> None:
        if isinstance(row_or_sheet, str):
            target_sheet = row_or_sheet
            r = int(col_or_row)
            c = int(raw_or_col)
            text = "" if raw is None else str(raw)
        else:
            target_sheet = sheet if sheet is not None else self._active_sheet
            r = int(row_or_sheet)
            c = int(col_or_row)
            text = str(raw_or_col)
        self._ensure_writable()
        self._wb.set_cell_input_r1c1(target_sheet, r, c, text)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.cell_committed.emit(canonical, r, c)
        self.cells_changed.emit(canonical)
        if self._wb.list_tables(canonical):
            self.tables_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()
        self._maybe_fire_worksheet_event("Worksheet_Change", canonical, (r, c, r, c))

    def get_cell_display(
        self,
        row_or_sheet: int | str,
        col_or_row: int,
        col: int | None = None,
        *,
        sheet: str | None = None,
    ) -> str:
        target_sheet, r, c, _ = self._resolve_cell_args(row_or_sheet, col_or_row, col, sheet)
        return self._wb.get_cell_display(target_sheet, r, c)

    def get_cell_raw(
        self,
        row_or_sheet: int | str,
        col_or_row: int,
        col: int | None = None,
        *,
        sheet: str | None = None,
    ) -> str:
        target_sheet, r, c, _ = self._resolve_cell_args(row_or_sheet, col_or_row, col, sheet)
        return self._wb.get_cell_raw(target_sheet, r, c)

    def get_cell_raw_r1c1(
        self,
        row_or_sheet: int | str,
        col_or_row: int,
        col: int | None = None,
        *,
        sheet: str | None = None,
    ) -> str:
        target_sheet, r, c, _ = self._resolve_cell_args(row_or_sheet, col_or_row, col, sheet)
        return self._wb.get_cell_raw_r1c1(target_sheet, r, c)

    def get_cell_display_raw(
        self,
        row_or_sheet: int | str,
        col_or_row: int,
        col: int | None = None,
        *,
        sheet: str | None = None,
    ) -> str:
        """The text to edit in the cell or formula bar, written for the Windows locale."""
        if self.get_r1c1_mode():
            raw = self.get_cell_raw_r1c1(row_or_sheet, col_or_row, col, sheet=sheet)
        else:
            raw = self.get_cell_raw(row_or_sheet, col_or_row, col, sheet=sheet)
        if not raw or raw.startswith("="):
            return user_entry.formula_for_user(raw)
        target_sheet, r, c, _ = self._resolve_cell_args(row_or_sheet, col_or_row, col, sheet)
        value = self._wb.get_cell_value(target_sheet, r, c)
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            return raw
        num_format = str(self.get_cell_style(r, c, sheet=target_sheet).get("num_format") or "")
        return user_entry.edit_text(raw, value, num_format, date_1904=self.get_date_1904())

    def get_cell_formula(
        self,
        row_or_sheet: int | str,
        col_or_row: int,
        col: int | None = None,
        *,
        sheet: str | None = None,
    ) -> str | None:
        target_sheet, r, c, _ = self._resolve_cell_args(row_or_sheet, col_or_row, col, sheet)
        return self._wb.get_cell_formula(target_sheet, r, c)

    def get_cell_value(
        self,
        row_or_sheet: int | str,
        col_or_row: int,
        col: int | None = None,
        *,
        sheet: str | None = None,
    ) -> Any:
        target_sheet, r, c, _ = self._resolve_cell_args(row_or_sheet, col_or_row, col, sheet)
        return self._wb.get_cell_value(target_sheet, r, c)

    def _resolve_axis_args(
        self,
        arg0: int | str,
        arg1: int | float | None = None,
        arg2: float | None = None,
        sheet: str | None = None,
    ) -> tuple[str, int, float | None]:
        if isinstance(arg0, str):
            return arg0, int(arg1), arg2  # type: ignore[arg-type]
        target_sheet = sheet if sheet is not None else self._active_sheet
        return target_sheet, int(arg0), None if arg1 is None else float(arg1)

    def set_col_width(
        self,
        col_or_sheet: int | str,
        width_or_col: float | int,
        width: float | None = None,
        *,
        sheet: str | None = None,
    ) -> None:
        if isinstance(col_or_sheet, str):
            target_sheet = col_or_sheet
            c = int(width_or_col)
            val = float(width)  # type: ignore[arg-type]
        else:
            target_sheet = sheet if sheet is not None else self._active_sheet
            c = int(col_or_sheet)
            val = float(width_or_col)
        self._ensure_writable()
        self._wb.set_col_width(target_sheet, c, val)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.axis_dimension_applied.emit(canonical, "col", c, c, val)
        self.dimensions_changed.emit(canonical)
        self._emit_undo_state()

    def get_col_width(
        self,
        col_or_sheet: int | str,
        col: int | None = None,
        *,
        sheet: str | None = None,
    ) -> float:
        target_sheet, c, _ = self._resolve_axis_args(col_or_sheet, col, None, sheet)
        return self._wb.get_col_width(target_sheet, c)

    def set_row_height(
        self,
        row_or_sheet: int | str,
        height_or_row: float | int,
        height: float | None = None,
        *,
        sheet: str | None = None,
    ) -> None:
        if isinstance(row_or_sheet, str):
            target_sheet = row_or_sheet
            r = int(height_or_row)
            val = float(height)  # type: ignore[arg-type]
        else:
            target_sheet = sheet if sheet is not None else self._active_sheet
            r = int(row_or_sheet)
            val = float(height_or_row)
        self._ensure_writable()
        self._wb.set_row_height(target_sheet, r, val)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.axis_dimension_applied.emit(canonical, "row", r, r, val)
        self.dimensions_changed.emit(canonical)
        self.cells_changed.emit(canonical)
        self.tables_changed.emit(canonical)
        self._emit_undo_state()

    def get_row_height(
        self,
        row_or_sheet: int | str,
        row: int | None = None,
        *,
        sheet: str | None = None,
    ) -> float:
        target_sheet, r, _ = self._resolve_axis_args(row_or_sheet, row, None, sheet)
        return self._wb.get_row_height(target_sheet, r)

    def set_col_widths_range(
        self,
        start_col: int,
        end_col: int,
        width: float | None = None,
        *,
        sheet: str | None = None,
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._ensure_writable()
        self._wb.set_col_widths_range(
            target_sheet, int(start_col), int(end_col), None if width is None else float(width)
        )
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.axis_dimension_applied.emit(
            canonical, "col", int(start_col), int(end_col), None if width is None else float(width)
        )
        self.dimensions_changed.emit(canonical)
        self._emit_undo_state()

    def set_row_heights_range(
        self,
        start_row: int,
        end_row: int,
        height: float | None = None,
        *,
        sheet: str | None = None,
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._ensure_writable()
        self._wb.set_row_heights_range(
            target_sheet, int(start_row), int(end_row), None if height is None else float(height)
        )
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.axis_dimension_applied.emit(
            canonical, "row", int(start_row), int(end_row), None if height is None else float(height)
        )
        self.dimensions_changed.emit(canonical)
        self.cells_changed.emit(canonical)
        self.tables_changed.emit(canonical)
        self._emit_undo_state()

    def get_uniform_col_width(
        self, start_col: int, end_col: int, *, sheet: str | None = None
    ) -> float | None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_uniform_col_width(target_sheet, int(start_col), int(end_col))

    def get_uniform_row_height(
        self, start_row: int, end_row: int, *, sheet: str | None = None
    ) -> float | None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_uniform_row_height(target_sheet, int(start_row), int(end_row))

    def _emit_structural_axis_mutation(self, target_sheet: str) -> None:
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.outline_changed.emit(canonical)
        self.dimensions_changed.emit(canonical)
        self.range_committed.emit(canonical)
        self.cells_changed.emit(canonical)
        self.style_changed.emit(canonical)
        self.tables_changed.emit(canonical)
        self.filters_changed.emit(canonical)
        self.cf_rules_changed.emit(canonical)
        self.validation_changed.emit(canonical)
        self.comments_changed.emit(canonical)
        self.page_setup_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()

    def insert_rows(
        self, row: int, count: int = 1, *, sheet: str | None = None
    ) -> None:
        """Insert ``count`` worksheet rows at 0-based ``row`` as one undoable step."""
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.insert_rows(target_sheet, int(row), int(count))
        self._emit_structural_axis_mutation(target_sheet)

    def delete_rows(
        self, row: int, count: int = 1, *, sheet: str | None = None
    ) -> None:
        """Delete ``count`` worksheet rows starting at 0-based ``row`` as one undoable step."""
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.delete_rows(target_sheet, int(row), int(count))
        self._emit_structural_axis_mutation(target_sheet)

    def insert_cols(
        self, col: int, count: int = 1, *, sheet: str | None = None
    ) -> None:
        """Insert ``count`` worksheet columns at 0-based ``col`` as one undoable step."""
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.insert_cols(target_sheet, int(col), int(count))
        self._emit_structural_axis_mutation(target_sheet)

    def delete_cols(
        self, col: int, count: int = 1, *, sheet: str | None = None
    ) -> None:
        """Delete ``count`` worksheet columns starting at 0-based ``col`` as one undoable step."""
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.delete_cols(target_sheet, int(col), int(count))
        self._emit_structural_axis_mutation(target_sheet)

    def shift_cells(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        *,
        insert: bool,
        down: bool,
        sheet: str | None = None,
    ) -> None:
        """Insert or delete a block of cells; the ones below it (``down``) or beside it follow."""
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.shift_cells(
            target_sheet, int(r0), int(c0), int(r1), int(c1), bool(insert), bool(down)
        )
        self._emit_structural_axis_mutation(target_sheet)

    def used_range(
        self, sheet: str | None = None
    ) -> tuple[tuple[int, int], tuple[int, int]] | None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.used_range(target_sheet)

    def _install_web_fetch_callback(self) -> None:
        if hasattr(self, "_cell_image_cache"):
            self._cell_image_cache.clear()
        if hasattr(self._wb, "set_web_fetch_callback"):
            self._wb.set_web_fetch_callback(self._fetch_webservice_url)

    @staticmethod
    def _decode_webservice_bytes(raw_bytes: bytes, headers: dict[str, str]) -> str:
        ctype = str(headers.get("content-type", "") or "")
        charset = "utf-8-sig"
        for part in ctype.split(";"):
            k, sep, v = part.strip().partition("=")
            if sep and k.strip().lower() == "charset":
                cand = v.strip().strip('"\'')
                if cand:
                    charset = cand
                break
        if charset.lower().replace("_", "-") in ("utf-8", "utf8"):
            charset = "utf-8-sig"
        try:
            return raw_bytes.decode(charset, errors="replace")
        except LookupError:
            return raw_bytes.decode("utf-8-sig", errors="replace")

    def _default_webservice_fetch(self, url: str) -> str | None:
        from hms_excel.net_security import safe_http_fetch

        raw_bytes, headers, _final_url = safe_http_fetch(
            url,
            allow_private_network=False,
            lan_allowlist=None,
        )
        return self._decode_webservice_bytes(raw_bytes, headers)

    def _fetch_webservice_url(self, url: str) -> str | None:
        handler = self._webservice_handler or self._default_webservice_fetch
        result = handler(url)
        if result is None:
            return None
        return result if isinstance(result, str) else str(result)

    @property
    def external_webservice_enabled(self) -> bool:
        """Return whether live external ``WEBSERVICE()`` network calls are trusted for this workbook."""
        return bool(self._wb.webservice_enabled())

    def set_external_webservice_enabled(self, enabled: bool, *, emit: bool = True) -> None:
        """Enable or disable live external ``WEBSERVICE()`` network calls for this workbook."""
        flag = bool(enabled)
        self._install_web_fetch_callback()
        self._wb.set_webservice_enabled(flag)
        self._external_webservice_enabled = flag
        if emit:
            self.external_webservice_changed.emit(flag)
            self.range_committed.emit(self._active_sheet)
            self.cells_changed.emit(self._active_sheet)
            self.dimensions_changed.emit(self._active_sheet)

    def set_webservice_handler(self, handler: Callable[[str], str | None] | None) -> None:
        """Override live ``WEBSERVICE()`` transport (pass ``None`` to restore SSRF-hardened default)."""
        self._webservice_handler = handler
        self._install_web_fetch_callback()
        self._wb.clear_webservice_cache()

    def blocked_webservice_urls(self) -> list[str]:
        """Return external ``WEBSERVICE()`` URLs blocked by the workbook Trust Gate."""
        return list(self._wb.blocked_webservice_urls())

    def clear_webservice_cache(self) -> None:
        """Clear cached external ``WEBSERVICE()`` and ``IMAGE()`` responses."""
        self._wb.clear_webservice_cache()
        self._cell_image_cache.clear()

    def set_image_fetch_handler(
        self, handler: Callable[[str], bytes | None] | None
    ) -> None:
        """Install an optional custom fetcher for in-cell ``=IMAGE()`` HTTP(S) URLs."""
        self._image_fetch_handler = handler
        self._cell_image_cache.clear()

    def _resolve_cell_image_bytes(self, source: str) -> bytes | None:
        from hms_excel.net_security import (
            decode_data_image_uri,
            is_supported_raster_image_bytes,
            safe_fetch_image_bytes,
        )

        if source.lstrip().lower().startswith("data:"):
            return decode_data_image_uri(source)
        if source in self._cell_image_cache:
            return self._cell_image_cache[source]
        raw: bytes | None = None
        try:
            if self._image_fetch_handler is not None:
                candidate = self._image_fetch_handler(source)
                if isinstance(candidate, (bytes, bytearray, memoryview)):
                    b = bytes(candidate)
                    if is_supported_raster_image_bytes(b):
                        raw = b
            else:
                raw = safe_fetch_image_bytes(source)
        except Exception:
            raw = None
        if len(self._cell_image_cache) >= 256:
            self._cell_image_cache.clear()
        self._cell_image_cache[source] = raw
        return raw

    def evaluate_cell_images_viewport(
        self,
        r0: int = 0,
        c0: int = 0,
        r1: int = 100,
        c1: int = 50,
        *,
        sheet: str | None = None,
    ) -> dict[tuple[int, int], dict[str, Any]]:
        """Evaluate visible ``=IMAGE()`` cells and resolve trusted bitmaps."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        prev_blocked = len(self._wb.blocked_webservice_urls())
        raw_map = dict(
            self._wb.evaluate_image_viewport(
                target_sheet, int(r0), int(c0), int(r1), int(c1)
            )
        )
        after_blocked = len(self._wb.blocked_webservice_urls())
        if after_blocked > prev_blocked:
            self.external_webservice_changed.emit(self.external_webservice_enabled)
        out: dict[tuple[int, int], dict[str, Any]] = {}
        for coord, meta in raw_map.items():
            entry = dict(meta)
            if bool(entry.get("blocked", False)):
                entry["bytes"] = None
            else:
                entry["bytes"] = self._resolve_cell_image_bytes(
                    str(entry.get("source") or "")
                )
            out[(int(coord[0]), int(coord[1]))] = entry
        return out

    def get_cell_image_info(
        self,
        row: int,
        col: int,
        *,
        sheet: str | None = None,
    ) -> dict[str, Any] | None:
        """Return evaluated ``=IMAGE()`` metadata (and resolved bytes if trusted) for one cell."""
        return self.evaluate_cell_images_viewport(
            row, col, row, col, sheet=sheet
        ).get((int(row), int(col)))

    def recalculate(self, *, clear_webservice_cache: bool = True) -> None:
        if clear_webservice_cache:
            self.clear_webservice_cache()
        prev_blocked = len(self._wb.blocked_webservice_urls())
        self._wb.recalculate()
        if len(self._wb.blocked_webservice_urls()) > prev_blocked:
            self.external_webservice_changed.emit(self.external_webservice_enabled)
        self.range_committed.emit(self._active_sheet)
        self.cells_changed.emit(self._active_sheet)
        self.dimensions_changed.emit(self._active_sheet)
        self._emit_charts_if_present(self._active_sheet)
        self.selection_changed.emit()

    def recalculate_sheet(
        self, sheet: str | None = None, *, clear_webservice_cache: bool = True
    ) -> str:
        """Recalculate active or specified worksheet and return its canonical name."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        if clear_webservice_cache:
            self.clear_webservice_cache()
        prev_blocked = len(self._wb.blocked_webservice_urls())
        self._wb.recalculate()
        if len(self._wb.blocked_webservice_urls()) > prev_blocked:
            self.external_webservice_changed.emit(self.external_webservice_enabled)
        self.range_committed.emit(canonical)
        self.cells_changed.emit(canonical)
        self.dimensions_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self.selection_changed.emit()
        return canonical

    def set_cells_bulk(
        self,
        entries: list[tuple[int, int, str]],
        *,
        sheet: str | None = None,
        auto_recalc: bool = True,
    ) -> int:
        target_sheet = sheet if sheet is not None else self._active_sheet
        count = int(self._wb.set_cells_bulk(target_sheet, entries, bool(auto_recalc)))
        if count <= 0:
            return 0
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_non_undoable_mutation()
        self.range_committed.emit(canonical)
        self.cells_changed.emit(canonical)
        if self._wb.list_tables(canonical):
            self.tables_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()
        return count

    def set_parallel_recalc(self, enabled: bool) -> None:
        self._wb.set_parallel_recalc(bool(enabled))

    def is_parallel_recalc_enabled(self) -> bool:
        return bool(self._wb.is_parallel_recalc_enabled())

    def formula_cell_count(self) -> int:
        return int(self._wb.formula_cell_count())

    def recalc_stats(self) -> dict[str, Any]:
        return dict(self._wb.recalc_stats())

    def get_calc_mode(self) -> str:
        return self._wb.get_calc_mode()

    def set_calc_mode(self, mode: str) -> None:
        if mode != self._wb.get_calc_mode():
            self._wb.set_calc_mode(mode)
            self._record_non_undoable_mutation()
        self.options_changed.emit()
        self.range_committed.emit(self._active_sheet)
        self.cells_changed.emit(self._active_sheet)
        self.dimensions_changed.emit(self._active_sheet)
        self._emit_charts_if_present(self._active_sheet)

    def get_date_1904(self) -> bool:
        return self._wb.get_date_1904()

    def set_date_1904(self, enabled: bool) -> None:
        flag = bool(enabled)
        if flag != self._wb.get_date_1904():
            self._wb.set_date_1904(flag)
            self._record_non_undoable_mutation()
        self.options_changed.emit()
        self.range_committed.emit(self._active_sheet)
        self.cells_changed.emit(self._active_sheet)
        self.dimensions_changed.emit(self._active_sheet)
        self._emit_charts_if_present(self._active_sheet)

    def _emit_option_recalc_refresh(self) -> None:
        self.options_changed.emit()
        self.range_committed.emit(self._active_sheet)
        self.cells_changed.emit(self._active_sheet)
        self.dimensions_changed.emit(self._active_sheet)
        self._emit_charts_if_present(self._active_sheet)

    def get_r1c1_mode(self) -> bool:
        return bool(self._wb.get_r1c1_mode())

    def set_r1c1_mode(self, enabled: bool) -> None:
        flag = bool(enabled)
        if flag != self.get_r1c1_mode():
            self._wb.set_r1c1_mode(flag)
            self._record_non_undoable_mutation()
        self._emit_option_recalc_refresh()

    def get_iterate(self) -> bool:
        return bool(self._wb.get_iterate())

    def set_iterate(self, enabled: bool) -> None:
        flag = bool(enabled)
        if flag != self.get_iterate():
            self._wb.set_iterate(flag)
            self._record_non_undoable_mutation()
        self._emit_option_recalc_refresh()

    def get_iterate_count(self) -> int:
        return int(self._wb.get_iterate_count())

    def set_iterate_count(self, count: int) -> None:
        val = int(count)
        if val != self.get_iterate_count():
            self._wb.set_iterate_count(val)
            self._record_non_undoable_mutation()
        self._emit_option_recalc_refresh()

    def get_iterate_delta(self) -> float:
        return float(self._wb.get_iterate_delta())

    def set_iterate_delta(self, delta: float) -> None:
        val = float(delta)
        if val != self.get_iterate_delta():
            self._wb.set_iterate_delta(val)
            self._record_non_undoable_mutation()
        self._emit_option_recalc_refresh()

    def format_preview(
        self,
        value: Any,
        fmt_pattern: str,
        col_width_chars: int = 0,
    ) -> tuple[str, int | None]:
        return self._wb.format_preview(value, fmt_pattern, int(col_width_chars))

    def has_circular_ref(self, row: int, col: int, *, sheet: str | None = None) -> bool:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.has_circular_ref(target_sheet, int(row), int(col))

    # ---- Phase 4: Defined Names, Spills, Show Formulas & Auditing ----

    @property
    def show_formulas(self) -> bool:
        """Return whether grid displays raw formula strings instead of evaluated results."""
        return self._show_formulas

    @show_formulas.setter
    def show_formulas(self, enabled: bool) -> None:
        self.set_show_formulas(enabled)

    def set_show_formulas(self, enabled: bool) -> None:
        flag = bool(enabled)
        if flag != self._show_formulas:
            self._show_formulas = flag
            self.show_formulas_changed.emit(flag)

    def list_defined_names(self) -> list[tuple[str, str | None, str, str]]:
        return self._wb.list_defined_names()

    def list_defined_names_detailed(self) -> list[dict[str, Any]]:
        return self._wb.list_defined_names_detailed()

    def is_defined_name_hidden(self, name: str, scope: str | None = None) -> bool | None:
        return self._wb.is_defined_name_hidden(name, scope)

    def eval_defined_name_preview(
        self,
        name: str,
        scope: str | None = None,
        *,
        sheet: str | None = None,
    ) -> str:
        active = sheet if sheet is not None else self._active_sheet
        return self._wb.eval_defined_name_preview(name, scope, active)

    def set_defined_name(
        self,
        name: str,
        formula_or_ref: str,
        scope: str | None = None,
        comment: str = "",
        hidden: bool | None = None,
    ) -> None:
        self._wb.set_defined_name(name, formula_or_ref, scope, comment, hidden)
        self._record_undoable_mutation()
        self.defined_names_changed.emit()
        if name.strip().lower() in ("_xlnm.print_area", "_xlnm.print_titles"):
            target = (self._find_canonical_sheet(scope) if scope else None) or self._active_sheet
            self.page_setup_changed.emit(target)
        self.range_committed.emit(self._active_sheet)
        self.cells_changed.emit(self._active_sheet)
        self._emit_charts_if_present(self._active_sheet)
        self._emit_undo_state()

    def delete_defined_name(self, name: str, scope: str | None = None) -> None:
        self._wb.delete_defined_name(name, scope)
        self._record_undoable_mutation()
        self.defined_names_changed.emit()
        if name.strip().lower() in ("_xlnm.print_area", "_xlnm.print_titles"):
            target = (self._find_canonical_sheet(scope) if scope else None) or self._active_sheet
            self.page_setup_changed.emit(target)
        self.range_committed.emit(self._active_sheet)
        self.cells_changed.emit(self._active_sheet)
        self._emit_charts_if_present(self._active_sheet)
        self._emit_undo_state()

    def get_spill_bounds(
        self, row: int, col: int, *, sheet: str | None = None
    ) -> tuple[int, int, int, int] | None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_spill_bounds(target_sheet, int(row), int(col))

    def get_spill_origin(
        self, row: int, col: int, *, sheet: str | None = None
    ) -> tuple[int, int] | None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_spill_origin(target_sheet, int(row), int(col))

    def trace_precedents(
        self, row: int, col: int, *, sheet: str | None = None
    ) -> list[tuple[str, int, int, int, int, bool]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.trace_precedents(target_sheet, int(row), int(col))

    def trace_dependents(
        self, row: int, col: int, *, sheet: str | None = None
    ) -> list[tuple[str, int, int, int, int, bool]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.trace_dependents(target_sheet, int(row), int(col))

    def evaluate_formula_steps(
        self, row: int, col: int, *, sheet: str | None = None
    ) -> list[tuple[str, int, int, str]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.evaluate_formula_steps(target_sheet, int(row), int(col))

    def add_trace_precedents(
        self,
        row: int | None = None,
        col: int | None = None,
        *,
        sheet: str | None = None,
    ) -> list[tuple[str, int, int, int, int, bool]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        r, c = (int(row), int(col)) if (row is not None and col is not None) else self._active_cell
        rects = self._wb.trace_precedents(canonical, r, c)
        if rects:
            self._traced_precedent_cells.setdefault(canonical.lower(), set()).add((r, c))
            self.audit_arrows_changed.emit()
        return rects

    def add_trace_dependents(
        self,
        row: int | None = None,
        col: int | None = None,
        *,
        sheet: str | None = None,
    ) -> list[tuple[str, int, int, int, int, bool]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        r, c = (int(row), int(col)) if (row is not None and col is not None) else self._active_cell
        rects = self._wb.trace_dependents(canonical, r, c)
        if rects:
            self._traced_dependent_cells.setdefault(canonical.lower(), set()).add((r, c))
            self.audit_arrows_changed.emit()
        return rects

    def remove_audit_arrows(self, *, sheet: str | None = None) -> None:
        if sheet is None:
            had_any = bool(self._traced_precedent_cells or self._traced_dependent_cells)
            self._traced_precedent_cells.clear()
            self._traced_dependent_cells.clear()
        else:
            key = sheet.lower()
            had_any = bool(
                self._traced_precedent_cells.pop(key, None)
                or self._traced_dependent_cells.pop(key, None)
            )
        if had_any:
            self.audit_arrows_changed.emit()

    def precedent_arrows(
        self, sheet: str | None = None
    ) -> list[tuple[tuple[int, int], tuple[str, int, int, int, int, bool]]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        coords = self._traced_precedent_cells.get(target_sheet.lower())
        if not coords:
            return []
        arrows: list[tuple[tuple[int, int], tuple[str, int, int, int, int, bool]]] = []
        for r, c in sorted(coords):
            try:
                rects = self._wb.trace_precedents(target_sheet, r, c)
            except ValueError:
                continue
            for rect in rects:
                arrows.append(((r, c), rect))
        return arrows

    def dependent_arrows(
        self, sheet: str | None = None
    ) -> list[tuple[tuple[int, int], tuple[str, int, int, int, int, bool]]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        coords = self._traced_dependent_cells.get(target_sheet.lower())
        if not coords:
            return []
        arrows: list[tuple[tuple[int, int], tuple[str, int, int, int, int, bool]]] = []
        for r, c in sorted(coords):
            try:
                rects = self._wb.trace_dependents(target_sheet, r, c)
            except ValueError:
                continue
            for rect in rects:
                arrows.append(((r, c), rect))
        return arrows

    def allocated_chunk_count(self, sheet: str | None = None) -> int:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.allocated_chunk_count(target_sheet)

    def can_undo(self) -> bool:
        return self._wb.can_undo()

    def can_redo(self) -> bool:
        return self._wb.can_redo()

    def _emit_undo_state(self) -> None:
        if self._wb.undo_group_depth() == 0:
            self.undo_state_changed.emit(self.can_undo(), self.can_redo())

    def _chart_sheet_names(self) -> set[str]:
        return {
            str(ch["sheet"])
            for ch in self._wb.list_charts(None)
            if ch.get("sheet")
        }

    def _pivot_sheet_names(self) -> set[str]:
        names = {
            str(pt["sheet"])
            for pt in self._wb.list_pivot_tables(None)
            if pt.get("sheet")
        }
        names |= {
            str(sl["sheet"])
            for sl in self._wb.list_pivot_slicers(None)
            if sl.get("sheet")
        }
        names |= {
            str(tl["sheet"])
            for tl in self._wb.list_pivot_timelines(None)
            if tl.get("sheet")
        }
        return names

    def _sparkline_sheet_names(self) -> set[str]:
        return {
            sh for sh in self._wb.sheet_names() if self._wb.list_sparkline_groups(sh)
        }

    @contextmanager
    def undo_group(self, label: str = "Batch Edit") -> Iterator[None]:
        """Group multiple workbook mutations into a single atomic undo/redo step."""
        old_sheets = self._wb.sheet_names()
        old_active = self._active_sheet
        old_chart_sheets = self._chart_sheet_names()
        old_pivot_sheets = self._pivot_sheet_names()
        old_sparkline_sheets = self._sparkline_sheet_names()
        self._wb.begin_undo_group(label)
        try:
            yield
        except BaseException:
            rolled = self._wb.cancel_undo_group()
            if rolled > 0:
                if self._wb.sheet_names() != old_sheets:
                    if old_active in self._wb.sheet_names():
                        self._active_sheet = old_active
                    elif self._wb.sheet_names():
                        self._active_sheet = self._wb.sheet_names()[0]
                    self.sheets_modified.emit()
                self.dimensions_changed.emit(self._active_sheet)
                self.style_changed.emit(self._active_sheet)
                self.freeze_panes_changed.emit(self._active_sheet)
                self.split_panes_changed.emit(self._active_sheet)
                self.view_mode_changed.emit(self._active_sheet)
                self.custom_views_changed.emit()
                self.range_committed.emit(self._active_sheet)
                self.cells_changed.emit(self._active_sheet)
                self.tables_changed.emit(self._active_sheet)
                self.filters_changed.emit(self._active_sheet)
                self.cf_rules_changed.emit(self._active_sheet)
                self.validation_changed.emit(self._active_sheet)
                self.outline_changed.emit(self._active_sheet)
                self.drawings_changed.emit(self._active_sheet)
                self.comments_changed.emit(self._active_sheet)
                self.hyperlinks_changed.emit(self._active_sheet)
                emitted_chart_sheets = {self._active_sheet}
                self.charts_changed.emit(self._active_sheet)
                for sh in sorted(old_chart_sheets | self._chart_sheet_names()):
                    if sh not in emitted_chart_sheets:
                        emitted_chart_sheets.add(sh)
                        self.charts_changed.emit(sh)
                emitted_pivot_sheets = {self._active_sheet}
                self.pivots_changed.emit(self._active_sheet)
                for sh in sorted(old_pivot_sheets | self._pivot_sheet_names()):
                    if sh not in emitted_pivot_sheets:
                        emitted_pivot_sheets.add(sh)
                        self.pivots_changed.emit(sh)
                emitted_spark_sheets = {self._active_sheet}
                self.sparklines_changed.emit(self._active_sheet)
                for sh in sorted(old_sparkline_sheets | self._sparkline_sheet_names()):
                    if sh not in emitted_spark_sheets:
                        emitted_spark_sheets.add(sh)
                        self.sparklines_changed.emit(sh)
                self.defined_names_changed.emit()
                self.page_setup_changed.emit(self._active_sheet)
                self.view_mode_changed.emit(self._active_sheet)
                self.protection_changed.emit(self._active_sheet)
            self._emit_undo_state()
            raise
        committed = self._wb.end_undo_group(label)
        if committed:
            self._record_undoable_mutation()
            self._emit_undo_state()

    def set_range_inputs(
        self,
        edits: list[tuple[int, int, str]],
        sheet: str | None = None,
    ) -> None:
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        if not edits:
            return
        self._wb.set_range_inputs(target_sheet, [(int(r), int(c), str(v)) for r, c, v in edits])
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        if len(edits) == 1:
            self.cell_committed.emit(canonical, int(edits[0][0]), int(edits[0][1]))
        self.range_committed.emit(canonical)
        self.cells_changed.emit(canonical)
        if self._wb.list_tables(canonical):
            self.tables_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()
        if edits:
            rs = [int(item[0]) for item in edits]
            cs = [int(item[1]) for item in edits]
            self._maybe_fire_worksheet_event(
                "Worksheet_Change",
                canonical,
                (min(rs), min(cs), max(rs), max(cs)),
            )

    def iter_non_empty_cells(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        sheet: str | None = None,
    ) -> list[tuple[int, int, str, float | None]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.iter_non_empty_cells(target_sheet, int(r0), int(c0), int(r1), int(c1))

    def _sync_active_sheet_after_history(
        self, old_sheets: list[str], old_active: str
    ) -> tuple[bool, tuple[str, str] | None, bool]:
        new_sheets = self._wb.sheet_names()
        if old_sheets == new_sheets:
            return False, None, False
        if len(new_sheets) == len(old_sheets):
            for old_s, new_s in zip(old_sheets, new_sheets):
                if old_s != new_s:
                    if old_s in self._sheet_view_state:
                        self._sheet_view_state[new_s] = self._sheet_view_state.pop(old_s)
                    if old_active == old_s:
                        self._active_sheet = new_s
                    return True, (old_s, new_s), False
            return True, None, False

        if self._find_canonical_sheet(self._active_sheet) is None:
            idx = old_sheets.index(old_active) if old_active in old_sheets else 0
            next_idx = min(idx, len(new_sheets) - 1)
            self._active_sheet = new_sheets[next_idx]
            saved = self._sheet_view_state.get(self._active_sheet)
            if saved is not None:
                self._active_cell, self._selection_ranges = saved[0], list(saved[1])
            else:
                self._active_cell = (0, 0)
                self._selection_ranges = [(0, 0, 0, 0)]
            return True, None, True
        return True, None, False

    def _emit_after_history(
        self,
        old_sheets: list[str],
        old_active: str,
        old_chart_sheets: set[str] | None = None,
        old_pivot_sheets: set[str] | None = None,
        old_sparkline_sheets: set[str] | None = None,
    ) -> None:
        list_changed, renamed_pair, active_switched = self._sync_active_sheet_after_history(
            old_sheets, old_active
        )
        self.undo_state_changed.emit(self.can_undo(), self.can_redo())
        self.dimensions_changed.emit(self._active_sheet)
        self.style_changed.emit(self._active_sheet)
        self.freeze_panes_changed.emit(self._active_sheet)
        self.split_panes_changed.emit(self._active_sheet)
        self.cells_changed.emit(self._active_sheet)
        self.tables_changed.emit(self._active_sheet)
        self.filters_changed.emit(self._active_sheet)
        self.cf_rules_changed.emit(self._active_sheet)
        self.validation_changed.emit(self._active_sheet)
        self.outline_changed.emit(self._active_sheet)
        self.drawings_changed.emit(self._active_sheet)
        self.comments_changed.emit(self._active_sheet)
        self.ink_changed.emit(self._active_sheet)
        self.track_changes_changed.emit()
        self.hyperlinks_changed.emit(self._active_sheet)
        emitted_chart_sheets = {self._active_sheet}
        self.charts_changed.emit(self._active_sheet)
        target_chart_sheets = self._chart_sheet_names()
        if old_chart_sheets:
            target_chart_sheets |= old_chart_sheets
        for sh in sorted(target_chart_sheets):
            if sh not in emitted_chart_sheets:
                emitted_chart_sheets.add(sh)
                self.charts_changed.emit(sh)
        emitted_pivot_sheets = {self._active_sheet}
        self.pivots_changed.emit(self._active_sheet)
        target_pivot_sheets = self._pivot_sheet_names()
        if old_pivot_sheets:
            target_pivot_sheets |= old_pivot_sheets
        for sh in sorted(target_pivot_sheets):
            if sh not in emitted_pivot_sheets:
                emitted_pivot_sheets.add(sh)
                self.pivots_changed.emit(sh)
                self.cells_changed.emit(sh)
        emitted_spark_sheets = {self._active_sheet}
        self.sparklines_changed.emit(self._active_sheet)
        target_spark_sheets = self._sparkline_sheet_names()
        if old_sparkline_sheets:
            target_spark_sheets |= old_sparkline_sheets
        for sh in sorted(target_spark_sheets):
            if sh not in emitted_spark_sheets:
                emitted_spark_sheets.add(sh)
                self.sparklines_changed.emit(sh)
        self.defined_names_changed.emit()
        self.page_setup_changed.emit(self._active_sheet)
        self.view_mode_changed.emit(self._active_sheet)
        self.custom_views_changed.emit()
        self.protection_changed.emit(self._active_sheet)
        self.external_webservice_changed.emit(self.external_webservice_enabled)
        self.audit_arrows_changed.emit()
        self.data_model_changed.emit()
        if renamed_pair is not None:
            self.sheet_renamed.emit(renamed_pair[0], renamed_pair[1])
        if list_changed:
            self.sheets_modified.emit()
        if active_switched:
            self.sheet_changed.emit(self._active_sheet)
            self.selection_changed.emit()
        self.history_reverted.emit()

    def undo(self) -> bool:
        self._ensure_writable()
        old_sheets = self._wb.sheet_names()
        old_active = self._active_sheet
        old_chart_sheets = self._chart_sheet_names()
        old_pivot_sheets = self._pivot_sheet_names()
        old_sparkline_sheets = self._sparkline_sheet_names()
        changed = self._wb.undo()
        if changed:
            if self._undo_cursor is not None:
                self._undo_cursor -= 1
                self._set_dirty(self._undo_cursor != 0)
            else:
                self._set_dirty(True)
            self._emit_after_history(
                old_sheets,
                old_active,
                old_chart_sheets,
                old_pivot_sheets,
                old_sparkline_sheets,
            )
        return changed

    def redo(self) -> bool:
        self._ensure_writable()
        old_sheets = self._wb.sheet_names()
        old_active = self._active_sheet
        old_chart_sheets = self._chart_sheet_names()
        old_pivot_sheets = self._pivot_sheet_names()
        old_sparkline_sheets = self._sparkline_sheet_names()
        changed = self._wb.redo()
        if changed:
            new_sheets = self._wb.sheet_names()
            for added in [s for s in new_sheets if s not in old_sheets]:
                meta = self._sheet_redo_metadata.get(added)
                if meta is None:
                    continue
                src_name = meta.get("move_after")
                target_idx: int | None = None
                if isinstance(src_name, str):
                    cur_names = self._wb.sheet_names()
                    src_idx = next(
                        (i for i, s in enumerate(cur_names) if s.lower() == src_name.lower()),
                        None,
                    )
                    added_idx = next(
                        (i for i, s in enumerate(cur_names) if s.lower() == added.lower()),
                        None,
                    )
                    if src_idx is not None and added_idx is not None:
                        cand_idx = src_idx if added_idx < src_idx else src_idx + 1
                        if 0 <= cand_idx < len(cur_names) and cand_idx != added_idx:
                            target_idx = cand_idx
                tab_rgb = meta.get("tab_color")
                hidden_row_ranges = [
                    (int(r0), int(r1)) for r0, r1 in meta.get("hidden_row_ranges", ())
                ]
                hidden_col_ranges = [
                    (int(c0), int(c1)) for c0, c1 in meta.get("hidden_col_ranges", ())
                ]
                self._wb.apply_duplicate_redo_metadata(
                    added,
                    target_idx,
                    None if tab_rgb is None else int(tab_rgb),
                    hidden_row_ranges,
                    hidden_col_ranges,
                )
            if self._undo_cursor is not None:
                self._undo_cursor += 1
                self._set_dirty(self._undo_cursor != 0)
            else:
                self._set_dirty(True)
            self._emit_after_history(
                old_sheets,
                old_active,
                old_chart_sheets,
                old_pivot_sheets,
                old_sparkline_sheets,
            )
        return changed

    def _collect_selection_stats(
        self,
        ranges: list[tuple[int, int, int, int]] | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        bounds = self._wb.used_range(target_sheet)
        if bounds is None:
            return {
                "count_all": 0,
                "num_count": 0,
                "average": None,
                "min": None,
                "max": None,
                "sum": None,
            }

        (ur0, uc0), (ur1, uc1) = bounds
        active_ranges = ranges if ranges is not None else self._selection_ranges
        dedup = len(active_ranges) > 1
        seen: set[tuple[int, int]] | None = set() if dedup else None

        total = 0.0
        num_count = 0
        count_all = 0
        min_val: float | None = None
        max_val: float | None = None

        for rng in active_ranges:
            r0, c0, r1, c1 = _normalize_range(*rng)
            ir0 = max(r0, ur0)
            ir1 = min(r1, ur1)
            ic0 = max(c0, uc0)
            ic1 = min(c1, uc1)
            if ir0 > ir1 or ic0 > ic1:
                continue

            for r, c, _display, num in self._wb.iter_non_empty_cells(
                target_sheet, ir0, ic0, ir1, ic1
            ):
                if seen is not None:
                    key = (r, c)
                    if key in seen:
                        continue
                    seen.add(key)
                count_all += 1
                if num is not None and math.isfinite(num):
                    fval = float(num)
                    total += fval
                    num_count += 1
                    if min_val is None or fval < min_val:
                        min_val = fval
                    if max_val is None or fval > max_val:
                        max_val = fval

        return {
            "count_all": count_all,
            "num_count": num_count,
            "average": (total / num_count) if num_count > 0 else None,
            "min": min_val,
            "max": max_val,
            "sum": total if num_count > 0 else None,
        }

    def selection_full_stats(
        self,
        ranges: list[tuple[int, int, int, int]] | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Compute Excel status-bar stats (count_all, num_count, average, min, max, sum)."""
        return self._collect_selection_stats(ranges, sheet)

    def selection_numeric_stats(
        self,
        ranges: list[tuple[int, int, int, int]] | None = None,
        sheet: str | None = None,
    ) -> tuple[float | None, int, float | None]:
        """Compute ``(avg, count, sum)`` across numeric cells in ``ranges``."""
        st = self._collect_selection_stats(ranges, sheet)
        if st["num_count"] == 0:
            return None, 0, None
        return st["average"], int(st["num_count"]), st["sum"]

    def find_cells(
        self,
        query: str,
        *,
        match_case: bool = False,
        match_entire_cell: bool = False,
        look_in: str | int = "values",
        by_columns: bool = False,
        whole_workbook: bool = False,
        sheet: str | None = None,
    ) -> list[tuple[str, int, int, str, str, str]]:
        """Find all matching populated cells across ``sheet`` or the whole workbook."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.find_cells(
            target_sheet,
            query,
            bool(match_case),
            bool(match_entire_cell),
            look_in,
            bool(by_columns),
            bool(whole_workbook),
        )

    def find_next(
        self,
        query: str,
        *,
        from_cell: tuple[int, int] | None = None,
        match_case: bool = False,
        match_entire_cell: bool = False,
        look_in: str | int = "values",
        by_columns: bool = False,
        whole_workbook: bool = False,
        sheet: str | None = None,
    ) -> tuple[str, int, int, str, str, str] | None:
        """Find the next matching cell after ``from_cell`` (wrapping around)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        r, c = from_cell if from_cell is not None else self._active_cell
        return self._wb.find_next(
            target_sheet,
            query,
            int(r),
            int(c),
            bool(match_case),
            bool(match_entire_cell),
            look_in,
            bool(by_columns),
            bool(whole_workbook),
        )

    def replace_one(
        self,
        row: int,
        col: int,
        query: str,
        replacement: str,
        *,
        match_case: bool = False,
        match_entire_cell: bool = False,
        look_in: str | int = "formulas",
        sheet: str | None = None,
    ) -> bool:
        """Replace matches inside a single cell through the undo stack."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        r, c = int(row), int(col)
        replaced = self._wb.replace_one(
            target_sheet,
            r,
            c,
            query,
            replacement,
            bool(match_case),
            bool(match_entire_cell),
            look_in,
        )
        if replaced:
            canonical = self._find_canonical_sheet(target_sheet) or target_sheet
            self._record_undoable_mutation()
            self.cell_committed.emit(canonical, r, c)
            self.range_committed.emit(canonical)
            self.cells_changed.emit(canonical)
            self._emit_charts_if_present(canonical)
            self._emit_undo_state()
        return replaced

    def replace_all(
        self,
        query: str,
        replacement: str,
        *,
        match_case: bool = False,
        match_entire_cell: bool = False,
        look_in: str | int = "formulas",
        by_columns: bool = False,
        whole_workbook: bool = False,
        sheet: str | None = None,
    ) -> int:
        """Atomically replace all matching cells across sheet(s) as one undo step."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        count = self._wb.replace_all(
            target_sheet,
            query,
            replacement,
            bool(match_case),
            bool(match_entire_cell),
            look_in,
            bool(by_columns),
            bool(whole_workbook),
        )
        if count > 0:
            canonical = self._find_canonical_sheet(target_sheet) or target_sheet
            self._record_undoable_mutation()
            if whole_workbook:
                for name in self._wb.sheet_names():
                    self.range_committed.emit(name)
                    self.cells_changed.emit(name)
            else:
                self.range_committed.emit(canonical)
                self.cells_changed.emit(canonical)
            self._emit_charts_if_present(canonical)
            self._emit_undo_state()
        return count

    def current_region_range(
        self,
        row: int,
        col: int,
        *,
        sheet: str | None = None,
    ) -> tuple[int, int, int, int]:
        """Compute Excel Ctrl+* Current Region around ``(row, col)`` using fast Rust detection."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        seed_r, seed_c = int(row), int(col)
        seed_m = self.merge_containing(seed_r, seed_c, sheet=target_sheet)
        sr0, sc0, sr1, sc1 = seed_m if seed_m is not None else (seed_r, seed_c, seed_r, seed_c)
        merges = self.merged_ranges(sheet=target_sheet)
        det = self.detect_current_region(seed_r, seed_c, sheet=target_sheet)

        if not merges:
            return det if det is not None else (sr0, sc0, sr1, sc1)

        # Only non-empty merges can connect or extend CurrentRegion.
        active_merges = [
            m
            for m in merges
            if self.iter_non_empty_cells(m[0], m[1], m[2], m[3], sheet=target_sheet)
        ]
        if det is None:
            r0, c0, r1, c1 = sr0, sc0, sr1, sc1
            touched = False
            if seed_m is not None:
                hr0, hc0 = max(0, sr0 - 1), max(0, sc0 - 1)
                hr1, hc1 = min(MAX_ROWS - 1, sr1 + 1), min(MAX_COLS - 1, sc1 + 1)
                for er, ec, _disp, _num in self.iter_non_empty_cells(
                    hr0, hc0, hr1, hc1, sheet=target_sheet
                ):
                    sub = self.detect_current_region(er, ec, sheet=target_sheet)
                    tr0, tc0, tr1, tc1 = sub if sub is not None else (er, ec, er, ec)
                    r0, c0, r1, c1 = min(r0, tr0), min(c0, tc0), max(r1, tr1), max(c1, tc1)
                    touched = True
            touching = [
                m
                for m in active_merges
                if m[0] <= sr1 + 1 and m[2] >= sr0 - 1 and m[1] <= sc1 + 1 and m[3] >= sc0 - 1
            ]
            for mr0, mc0, mr1, mc1 in touching:
                r0, c0, r1, c1 = min(r0, mr0), min(c0, mc0), max(r1, mr1), max(c1, mc1)
                touched = True
            if not touched:
                return sr0, sc0, sr1, sc1
        else:
            r0, c0, r1, c1 = min(det[0], sr0), min(det[1], sc0), max(det[2], sr1), max(det[3], sc1)

        if not active_merges and det is not None:
            return r0, c0, r1, c1

        changed = True
        while changed:
            changed = False
            for mr0, mc0, mr1, mc1 in active_merges:
                if mr0 <= r1 + 1 and mr1 >= r0 - 1 and mc0 <= c1 + 1 and mc1 >= c0 - 1:
                    sub = self.detect_current_region(mr0, mc0, sheet=target_sheet)
                    tr0, tc0, tr1, tc1 = sub if sub is not None else (mr0, mc0, mr1, mc1)
                    nr0 = min(r0, mr0, tr0)
                    nc0 = min(c0, mc0, tc0)
                    nr1 = max(r1, mr1, tr1)
                    nc1 = max(c1, mc1, tc1)
                    if (nr0, nc0, nr1, nc1) != (r0, c0, r1, c1):
                        r0, c0, r1, c1 = nr0, nc0, nr1, nc1
                        changed = True
            hr0, hc0 = max(0, r0 - 1), max(0, c0 - 1)
            hr1, hc1 = min(MAX_ROWS - 1, r1 + 1), min(MAX_COLS - 1, c1 + 1)
            for er, ec, _disp, _num in self.iter_non_empty_cells(
                hr0, hc0, hr1, hc1, sheet=target_sheet
            ):
                if not (r0 <= er <= r1 and c0 <= ec <= c1):
                    sub = self.detect_current_region(er, ec, sheet=target_sheet)
                    if sub is not None:
                        nr0 = min(r0, sub[0])
                        nc0 = min(c0, sub[1])
                        nr1 = max(r1, sub[2])
                        nc1 = max(c1, sub[3])
                        if (nr0, nc0, nr1, nc1) != (r0, c0, r1, c1):
                            r0, c0, r1, c1 = nr0, nc0, nr1, nc1
                            changed = True
        return r0, c0, r1, c1

    def go_to_special(
        self,
        cell_type: str | int,
        ranges: list[tuple[int, int, int, int]] | None = None,
        *,
        sheet: str | None = None,
        select: bool = False,
        value_mask: int | None = None,
    ) -> list[tuple[int, int]]:
        """Locate cells matching ``XlCellType`` within ``ranges`` or ``used_range``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        if isinstance(cell_type, str) and cell_type.strip().lower() in (
            "current_region",
            "currentregion",
            "xlcelltypecurrentregion",
        ):
            canonical = self._find_canonical_sheet(target_sheet) or target_sheet
            anchor_r, anchor_c = self._active_cell
            r0, c0, r1, c1 = self.current_region_range(anchor_r, anchor_c, sheet=canonical)
            if select:
                if not self._is_range_selectable(r0, c0, r1, c1, sheet=canonical):
                    return []
                if canonical != self._active_sheet:
                    self.set_active_sheet(canonical)
                self.set_selection((anchor_r, anchor_c), [(r0, c0, r1, c1)])
            area = (r1 - r0 + 1) * (c1 - c0 + 1)
            if area <= 100_000:
                return [(rr, cc) for rr in range(r0, r1 + 1) for cc in range(c0, c1 + 1)]
            return [(r0, c0), (r1, c1)]
        norm_ranges = (
            [_normalize_range(*rng) for rng in ranges]
            if ranges is not None
            else None
        )
        coords = self._wb.go_to_special(
            target_sheet,
            cell_type,
            norm_ranges,
            None if value_mask is None else int(value_mask),
        )
        if select and coords:
            canonical = self._find_canonical_sheet(target_sheet) or target_sheet
            if canonical != self._active_sheet:
                self.set_active_sheet(canonical)
            self.set_selection(coords[0], coalesce_coords_to_ranges(coords))
        return coords

    def apply_style_range(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        patch: dict[str, Any] | str,
        *,
        sheet: str | None = None,
    ) -> None:
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        nr0, nc0, nr1, nc1 = _normalize_range(r0, c0, r1, c1)
        payload = patch if isinstance(patch, str) else json.dumps(patch)
        self._wb.apply_style_range(target_sheet, nr0, nc0, nr1, nc1, payload)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.style_range_applied.emit(canonical, [(nr0, nc0, nr1, nc1)], payload)
        self.style_changed.emit(canonical)
        self.range_committed.emit(canonical)
        self.cells_changed.emit(canonical)
        self._emit_undo_state()

    def apply_style_ranges(
        self,
        ranges: list[tuple[int, int, int, int]],
        patch: dict[str, Any] | str,
        *,
        sheet: str | None = None,
    ) -> None:
        if not ranges:
            return
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        payload = patch if isinstance(patch, str) else json.dumps(patch)
        if len(ranges) == 1:
            nr0, nc0, nr1, nc1 = _normalize_range(*ranges[0])
            self._wb.apply_style_range(target_sheet, nr0, nc0, nr1, nc1, payload)
            self._record_undoable_mutation()
        else:
            with self.undo_group("Apply Style"):
                for rng in ranges:
                    nr0, nc0, nr1, nc1 = _normalize_range(*rng)
                    self._wb.apply_style_range(target_sheet, nr0, nc0, nr1, nc1, payload)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        norm_list = [_normalize_range(*rng) for rng in ranges]
        self.style_range_applied.emit(canonical, norm_list, payload)
        self.style_changed.emit(canonical)
        self.range_committed.emit(canonical)
        self.cells_changed.emit(canonical)
        self._emit_undo_state()

    def get_cell_style(
        self,
        row: int,
        col: int,
        *,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return json.loads(self._wb.get_cell_style_json(target_sheet, int(row), int(col)))

    def get_cell_style_json(
        self,
        row: int,
        col: int,
        *,
        sheet: str | None = None,
    ) -> str:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_cell_style_json(target_sheet, int(row), int(col))

    def get_style_by_id(self, style_id: int) -> dict[str, Any]:
        return json.loads(self._wb.get_style_json_by_id(int(style_id)))

    def get_axis_styles(
        self, sheet: str | None = None
    ) -> tuple[int, list[tuple[int, int]], list[tuple[int, int]]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_axis_styles(target_sheet)

    def iter_row_styles(
        self, r0: int, r1: int, sheet: str | None = None
    ) -> list[tuple[int, int]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.iter_row_styles(target_sheet, int(r0), int(r1))

    def iter_col_styles(
        self, c0: int, c1: int, sheet: str | None = None
    ) -> list[tuple[int, int]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.iter_col_styles(target_sheet, int(c0), int(c1))

    def iter_styled_cells(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        sheet: str | None = None,
    ) -> list[tuple[int, int, str, float | None, int, int | None, str]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.iter_styled_cells(target_sheet, int(r0), int(c0), int(r1), int(c1))

    def iter_shown_cells(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        sheet: str | None = None,
    ) -> list[tuple[int, int, str, float | None, int, int | None, str]]:
        """``iter_styled_cells`` with numbers written with the Windows separators, for the screen."""
        cells = self.iter_styled_cells(r0, c0, r1, c1, sheet=sheet)
        if user_entry.entry_locale().decimal == ".":
            return cells
        dates: dict[int, bool] = {}
        shown = []
        for cell in cells:
            r, c, disp, num, sid, color, kind = cell
            if num is not None and ("." in disp or "," in disp):
                if sid not in dates:
                    fmt = str(self.get_style_by_id(sid).get("num_format") or "")
                    dates[sid] = user_entry.is_date_format(fmt)
                if not dates[sid]:
                    cell = (r, c, user_entry.show_number_text(disp), num, sid, color, kind)
            shown.append(cell)
        return shown

    def digit_px(self, sheet: str | None = None) -> float:
        """Pixels of a digit of the Normal font, the unit of column widths."""
        return float(self._wb.digit_px(sheet if sheet is not None else self._active_sheet))

    def theme_xml(self) -> str | None:
        """XML of the theme of the file, if it has one."""
        return self._wb.theme_xml()

    def normal_font(self, sheet: str | None = None) -> tuple[str, float]:
        """Name and size of the font of the Normal style, which columns and rows are measured by."""
        name, size = self._wb.normal_font(sheet if sheet is not None else self._active_sheet)
        return str(name), float(size)

    def rich_text_runs(
        self, r0: int, c0: int, r1: int, c1: int, sheet: str | None = None
    ) -> dict[tuple[int, int], list[dict[str, Any]]]:
        """Character formats of the cells in the range that have any."""
        target = sheet if sheet is not None else self._active_sheet
        return {
            (int(r), int(c)): list(self._wb.get_cell_rich_text(target, r, c) or [])
            for r, c in self._wb.rich_text_cells(target, r0, c0, r1, c1)
        }

    def set_rich_texts(
        self,
        edits: list[tuple[int, int, list[dict[str, Any]]]],
        *,
        sheet: str | None = None,
    ) -> None:
        """Give the characters of text cells formats of their own; the texts stay as they are."""
        if not edits:
            return
        self._ensure_writable()
        target = sheet if sheet is not None else self._active_sheet
        canonical = self._find_canonical_sheet(target) or target
        self._wb.set_rich_texts(canonical, [(int(r), int(c), list(runs)) for r, c, runs in edits])
        self._record_undoable_mutation()
        self.style_changed.emit(canonical)
        self.cells_changed.emit(canonical)
        self._emit_undo_state()

    def cell_text_unfitted(self, row: int, col: int, sheet: str | None = None) -> str:
        """The formatted text of a number, as if its column were wide enough."""
        target = sheet if sheet is not None else self._active_sheet
        text = str(self._wb.cell_text_unfitted(target, int(row), int(col)) or "")
        if user_entry.entry_locale().decimal == ".":
            return text
        fmt = str(self.get_cell_style(row, col, sheet=target).get("num_format") or "")
        return text if user_entry.is_date_format(fmt) else user_entry.show_number_text(text)

    def iter_default_style_overrides(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        sheet: str | None = None,
    ) -> list[tuple[int, int]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.iter_default_style_overrides(
            target_sheet, int(r0), int(c0), int(r1), int(c1)
        )

    def merge_cells(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        *,
        sheet: str | None = None,
    ) -> None:
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        nr0, nc0, nr1, nc1 = _normalize_range(r0, c0, r1, c1)
        self._wb.merge_cells(target_sheet, nr0, nc0, nr1, nc1)
        if nr0 == nr1 and nc0 == nc1:
            return
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.merge_op_applied.emit(canonical, "merge", (nr0, nc0, nr1, nc1))
        self.style_changed.emit(canonical)
        self.range_committed.emit(canonical)
        self.cells_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()

    def unmerge_cells(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        *,
        sheet: str | None = None,
    ) -> None:
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        nr0, nc0, nr1, nc1 = _normalize_range(r0, c0, r1, c1)
        self._wb.unmerge_cells(target_sheet, nr0, nc0, nr1, nc1)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.merge_op_applied.emit(canonical, "unmerge", (nr0, nc0, nr1, nc1))
        self.style_changed.emit(canonical)
        self.range_committed.emit(canonical)
        self.cells_changed.emit(canonical)
        self._emit_undo_state()

    def merged_ranges(self, sheet: str | None = None) -> list[tuple[int, int, int, int]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.merged_ranges(target_sheet)

    def merge_containing(
        self, row: int, col: int, sheet: str | None = None
    ) -> tuple[int, int, int, int] | None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.merge_containing(target_sheet, int(row), int(col))

    def set_freeze_panes(
        self, rows: int, cols: int, *, sheet: str | None = None
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.set_freeze_panes(target_sheet, int(rows), int(cols))
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.freeze_panes_changed.emit(canonical)
        self.style_changed.emit(canonical)
        self._emit_undo_state()

    def get_freeze_panes(self, sheet: str | None = None) -> tuple[int, int]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_freeze_panes(target_sheet)

    def set_split_panes(
        self,
        rows: int,
        cols: int,
        *,
        active_pane: str | None = None,
        sheet: str | None = None,
    ) -> None:
        """Set interactive 4-quadrant split pane divider row/col on ``sheet`` (undoable)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.set_split_panes(
            target_sheet, int(rows), int(cols), active_pane=active_pane
        )
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.freeze_panes_changed.emit(canonical)
        self.split_panes_changed.emit(canonical)
        self.style_changed.emit(canonical)
        self._emit_undo_state()

    def get_split_panes(self, sheet: str | None = None) -> tuple[int, int]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return tuple(self._wb.get_split_panes(target_sheet))  # type: ignore[return-value]

    def get_split_active_pane(self, sheet: str | None = None) -> str | None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_split_active_pane(target_sheet)

    def set_split_active_pane(
        self, active_pane: str | None, *, sheet: str | None = None
    ) -> None:
        """Update the active split quadrant name on ``sheet`` without adding an undo entry."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.set_split_active_pane(target_sheet, active_pane)

    def col_x_offset(
        self,
        col: int,
        *,
        sheet: str | None = None,
        default_col_px: float = 64.0,
    ) -> float:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return float(
            self._wb.col_x_offset(
                target_sheet, int(col), default_col_px=float(default_col_px)
            )
        )

    def row_y_offset(
        self,
        row: int,
        *,
        sheet: str | None = None,
        default_row_px: float = 20.0,
    ) -> float:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return float(
            self._wb.row_y_offset(
                target_sheet, int(row), default_row_px=float(default_row_px)
            )
        )

    def sheet_scroll_offset(
        self,
        left_col: int,
        top_row: int,
        *,
        sheet: str | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> tuple[float, float]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        ox, oy = self._wb.sheet_scroll_offset(
            target_sheet,
            int(left_col),
            int(top_row),
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        return float(ox), float(oy)

    def sheet_scroll_geometry(
        self,
        left_col: int,
        top_row: int,
        *,
        sheet: str | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> tuple[float, float, float, float]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        fx, fy, dx, dy = self._wb.sheet_scroll_geometry(
            target_sheet,
            int(left_col),
            int(top_row),
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        return float(fx), float(fy), float(dx), float(dy)

    def copy_selection_tsv(
        self,
        rng: tuple[int, int, int, int] | None = None,
        *,
        sheet: str | None = None,
        rows: list[int] | None = None,
    ) -> str:
        """Return quoted Excel TSV text for ``rng`` (or only its ``rows``)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        r0, c0, r1, c1 = _normalize_range(*(rng if rng is not None else self.selection_range()))
        bounds = self._wb.used_range(target_sheet)
        if bounds is None:
            n_rows = r1 - r0 + 1
            cols = c1 - c0 + 1
            if n_rows * cols > 100_000:
                return ""
            return "\n".join("\t".join("" for _ in range(cols)) for _ in range(n_rows))

        (ur0, uc0), (ur1, uc1) = bounds
        eff_r0 = max(r0, ur0)
        eff_c0 = max(c0, uc0)
        eff_r1 = min(r1, ur1)
        eff_c1 = min(c1, uc1)
        if eff_r0 > eff_r1 or eff_c0 > eff_c1:
            n_rows = r1 - r0 + 1
            cols = c1 - c0 + 1
            if n_rows * cols > 100_000:
                return ""
            return "\n".join("\t".join("" for _ in range(cols)) for _ in range(n_rows))

        if (eff_r1 - r0 + 1) * (eff_c1 - c0 + 1) > 100_000 or (
            (eff_r1 - eff_r0 + 1) * (eff_c1 - eff_c0 + 1) > 100_000
        ):
            return ""

        sparse_vals = {
            (r, c): quote_tsv_cell(disp)
            for r, c, disp, *_ in self.iter_shown_cells(
                eff_r0, eff_c0, eff_r1, eff_c1, sheet=target_sheet
            )
            if disp
        }
        lines: list[str] = []
        for r in range(r0, eff_r1 + 1) if rows is None else rows:
            row_vals = [sparse_vals.get((r, c), "") for c in range(c0, eff_c1 + 1)]
            lines.append("\t".join(row_vals))
        return "\n".join(lines)

    def copy_rich_snapshot(
        self,
        rng: tuple[int, int, int, int] | None = None,
        *,
        sheet: str | None = None,
        cut: bool = False,
    ) -> dict[str, Any]:
        """Capture rich cell snapshot (formulas, values, styles, comments, hyperlinks) for Copy/Cut/Paste Special."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        r0, c0, r1, c1 = _normalize_range(*(rng if rng is not None else self.selection_range()))

        bounds = self._wb.used_range(canonical)
        for cmt in self.list_comments(canonical):
            cr, cc = int(cmt["row"]), int(cmt["col"])
            if r0 <= cr <= r1 and c0 <= cc <= c1:
                if bounds is None:
                    bounds = ((cr, cc), (cr, cc))
                else:
                    bounds = (
                        (min(bounds[0][0], cr), min(bounds[0][1], cc)),
                        (max(bounds[1][0], cr), max(bounds[1][1], cc)),
                    )
        for hl in self.list_cell_hyperlinks(canonical):
            hr, hc = int(hl["row"]), int(hl["col"])
            if r0 <= hr <= r1 and c0 <= hc <= c1:
                if bounds is None:
                    bounds = ((hr, hc), (hr, hc))
                else:
                    bounds = (
                        (min(bounds[0][0], hr), min(bounds[0][1], hc)),
                        (max(bounds[1][0], hr), max(bounds[1][1], hc)),
                    )
        eff_r1 = r1
        eff_c1 = c1
        if r1 == MAX_ROWS - 1:
            eff_r1 = max(r0, min(r1, bounds[1][0])) if bounds is not None else r0
        if c1 == MAX_COLS - 1:
            eff_c1 = max(c0, min(c1, bounds[1][1])) if bounds is not None else c0

        area = (eff_r1 - r0 + 1) * (eff_c1 - c0 + 1)
        styles_by_id: dict[int, dict[str, Any]] = {0: self._wb.get_style_json_by_id(0)}
        cells: dict[tuple[int, int], dict[str, Any]] = {}

        if area > 100_000:
            return {
                "mode": "cut" if cut else "copy",
                "source_bridge_id": id(self),
                "sheet": canonical,
                "range": (r0, c0, eff_r1, eff_c1),
                "rows": max(1, eff_r1 - r0 + 1),
                "cols": max(1, eff_c1 - c0 + 1),
                "tsv": "",
                "styles": styles_by_id,
                "cells": cells,
                "too_large": True,
            }

        # Copying a filtered list takes only the rows the user sees.
        shown = [r for r in range(r0, eff_r1 + 1) if not self.is_row_filter_hidden(r, canonical)]
        rows = None if cut or not shown or len(shown) == eff_r1 - r0 + 1 else shown
        place = {r: i for i, r in enumerate(rows or range(r0, eff_r1 + 1))}
        tsv = self.copy_selection_tsv((r0, c0, eff_r1, eff_c1), sheet=canonical, rows=rows)

        rich = self.rich_text_runs(r0, c0, eff_r1, eff_c1, sheet=canonical)
        styled_entries = self.iter_styled_cells(r0, c0, eff_r1, eff_c1, sheet=canonical)
        for r, c, disp, _num, sid, _clr, kind in styled_entries:
            if r not in place:
                continue
            sid_int = int(sid)
            if sid_int not in styles_by_id:
                styles_by_id[sid_int] = self._wb.get_style_json_by_id(sid_int)
            raw = self._wb.get_cell_raw(canonical, r, c)
            origin = self._wb.get_spill_origin(canonical, r, c)
            spill_child = False
            if origin is not None and tuple(origin) != (r, c):
                orow, ocol = int(origin[0]), int(origin[1])
                spill_child = r0 <= orow <= eff_r1 and c0 <= ocol <= eff_c1
                if not spill_child and not raw:
                    val = self._wb.get_cell_value(canonical, r, c)
                    raw = self._scalar_value_to_input(val, kind, disp)
            val = self._wb.get_cell_value(canonical, r, c)
            cells[(place[r], c - c0)] = {
                "raw": raw,
                "value": val,
                "display": disp,
                "kind": kind,
                "style_id": sid_int,
                "spill_child": spill_child,
                "comment": None,
                "comment_author": None,
                "hyperlink": None,
                "runs": rich.get((r, c)),
            }

        for cmt in self.list_comments(canonical):
            cr, cc = int(cmt["row"]), int(cmt["col"])
            if cr in place and c0 <= cc <= eff_c1:
                entry = cells.setdefault(
                    (place[cr], cc - c0),
                    {
                        "raw": "",
                        "value": None,
                        "display": "",
                        "kind": "empty",
                        "style_id": 0,
                        "spill_child": False,
                        "comment": None,
                        "comment_author": None,
                        "hyperlink": None,
                    },
                )
                entry["comment"] = str(cmt.get("text") or "")
                entry["comment_author"] = cmt.get("author")

        for hl in self.list_cell_hyperlinks(canonical):
            hr, hc = int(hl["row"]), int(hl["col"])
            if hr in place and c0 <= hc <= eff_c1:
                entry = cells.setdefault(
                    (place[hr], hc - c0),
                    {
                        "raw": "",
                        "value": None,
                        "display": "",
                        "kind": "empty",
                        "style_id": 0,
                        "spill_child": False,
                        "comment": None,
                        "comment_author": None,
                        "hyperlink": None,
                    },
                )
                entry["hyperlink"] = dict(hl)

        return {
            "mode": "cut" if cut else "copy",
            "source_bridge_id": id(self),
            "sheet": canonical,
            "range": (r0, c0, eff_r1, eff_c1),
            "rows": len(place),
            "cols": eff_c1 - c0 + 1,
            "row_list": rows,
            "tsv": tsv,
            "styles": styles_by_id,
            "cells": cells,
            "too_large": False,
        }

    @staticmethod
    def _scalar_value_to_input(val: Any, kind: str, display: str) -> str:
        if val is None or kind == "empty":
            return ""
        if isinstance(val, bool) or kind == "bool":
            return "TRUE" if bool(val) else "FALSE"
        if isinstance(val, (int, float)):
            if isinstance(val, float) and math.isfinite(val) and val.is_integer():
                return str(int(val))
            return repr(val) if isinstance(val, float) else str(val)
        return str(val) if val is not None else display

    @staticmethod
    def _format_arithmetic_result(val: float) -> str:
        if not math.isfinite(val):
            return "#NUM!"
        if val == 0.0:
            return "0"
        if val.is_integer() and abs(val) < 1e15:
            return str(int(val))
        return f"{val:.15g}"

    def apply_rich_paste(
        self,
        snapshot: dict[str, Any],
        dst_r: int,
        dst_c: int,
        *,
        dst_sheet: str | None = None,
        paste_mode: str = "all",
        operation: str = "none",
        skip_blanks: bool = False,
        transpose: bool = False,
        clear_cut_source: bool = True,
        repeat: tuple[int, int] = (1, 1),
    ) -> tuple[int, int, int, int] | None:
        """Apply rich Copy/Cut/Paste Special snapshot onto ``(dst_r, dst_c)`` atomically.

        ``repeat`` pastes the block several times ``(down, across)``, in the visible rows only.
        """
        if snapshot.get("too_large"):
            return None
        target_sheet = dst_sheet if dst_sheet is not None else self._active_sheet
        canonical_dst = self._find_canonical_sheet(target_sheet) or target_sheet
        src_sheet = str(snapshot["sheet"])
        sr0, sc0, sr1, sc1 = (int(v) for v in snapshot["range"])
        row_list = snapshot.get("row_list") or range(sr0, sr1 + 1)
        src_rows = max(1, len(row_list))
        src_cols = max(1, sc1 - sc0 + 1)
        dst_rows, dst_cols = (src_cols, src_rows) if transpose else (src_rows, src_cols)
        repeated = tuple(repeat) != (1, 1)
        dst_rows *= repeat[0]
        dst_cols *= repeat[1]
        down, across = (repeat[1], repeat[0]) if transpose else repeat
        dr_max = min(MAX_ROWS - 1, dst_r + dst_rows - 1)
        dc_max = min(MAX_COLS - 1, dst_c + dst_cols - 1)
        if dst_r < 0 or dst_c < 0 or dst_r >= MAX_ROWS or dst_c >= MAX_COLS:
            return None

        is_cut = str(snapshot.get("mode", "copy")) == "cut"
        same_bridge = (
            snapshot.get("source_bridge_id") in (None, id(self))
            and not bool(snapshot.get("external", False))
        )
        src_cells: dict[tuple[int, int], dict[str, Any]] = snapshot.get("cells", {})
        styles_map: dict[int, dict[str, Any]] = snapshot.get("styles", {})

        for mr0, mc0, mr1, mc1 in self.merged_ranges(canonical_dst):
            if not (mr1 < dst_r or mr0 > dr_max or mc1 < dst_c or mc0 > dc_max):
                contains_whole = dst_r <= mr0 and mr1 <= dr_max and dst_c <= mc0 and mc1 <= dc_max
                single_anchor = dst_rows == 1 and dst_cols == 1 and (dst_r, dst_c) == (mr0, mc0)
                if not contains_whole and not single_anchor:
                    raise ValueError("Cannot change part of a merged cell.")

        canonical_src = self._find_canonical_sheet(src_sheet)
        if paste_mode == "link" and (not same_bridge or canonical_src is None):
            raise ValueError("Paste Link requires a worksheet source in this workbook.")

        dst_styled_sids: dict[tuple[int, int], int] = {}
        dst_default_overrides: set[tuple[int, int]] = set()
        dst_row_sids: dict[int, int] = {}
        dst_col_sids: dict[int, int] = {}
        dst_default_sid = 0
        if paste_mode in (
            "all",
            "all_except_borders",
            "formats",
            "values_numfmt",
            "formulas_numfmt",
        ):
            dst_styled_sids = {
                (r, c): int(sid)
                for r, c, _d, _n, sid, _clr, _k in self.iter_styled_cells(
                    dst_r, dst_c, dr_max, dc_max, sheet=canonical_dst
                )
            }
            dst_default_overrides = set(
                self.iter_default_style_overrides(
                    dst_r, dst_c, dr_max, dc_max, sheet=canonical_dst
                )
            )
            dst_row_sids = dict(self.iter_row_styles(dst_r, dr_max, sheet=canonical_dst))
            dst_col_sids = dict(self.iter_col_styles(dst_c, dc_max, sheet=canonical_dst))
            dst_default_sid = int(self._wb.get_axis_styles(canonical_dst)[0])

        def _eff_dst_sid(tr: int, tc: int) -> int:
            if (tr, tc) in dst_styled_sids:
                return dst_styled_sids[(tr, tc)]
            if (tr, tc) in dst_default_overrides:
                return 0
            if tr in dst_row_sids:
                return dst_row_sids[tr]
            if tc in dst_col_sids:
                return dst_col_sids[tc]
            return dst_default_sid

        if is_cut and same_bridge and paste_mode == "all":
            label = "Cut and Paste"
        elif paste_mode == "all_except_borders":
            label = "Paste All Except Borders"
        elif paste_mode == "formulas_numfmt":
            label = "Paste Formulas & Number Formatting"
        elif paste_mode == "values_numfmt":
            label = "Paste Values & Number Formatting"
        elif paste_mode == "link":
            label = "Paste Link"
        else:
            label = f"Paste {paste_mode.title()}"
        edits: list[tuple[int, int, str]] = []
        style_coords: dict[int, list[tuple[int, int]]] = {}
        numfmt_coords: dict[str, list[tuple[int, int]]] = {}
        comment_ops: list[tuple[int, int, str | None, str | None]] = []
        hyperlink_ops: list[tuple[int, int, dict[str, Any] | None]] = []
        rich_ops: list[tuple[int, int, list[dict[str, Any]]]] = []
        same_sheet_link = (
            canonical_src is not None and canonical_src.lower() == canonical_dst.lower()
        )
        link_prefix = "" if same_sheet_link or canonical_src is None else f"{quote_sheet_name(canonical_src)}!"

        moved_cells: list[tuple[str, int, int, bool, str]] = []
        moved_names: list[tuple[str, str | None, str]] = []
        moving = (
            is_cut
            and same_bridge
            and clear_cut_source
            and paste_mode == "all"
            and operation == "none"
            and canonical_src is not None
        )
        if moving:
            moved_cells, moved_names = self._wb.moved_references(
                canonical_src, sr0, sc0, sr1, sc1, canonical_dst, dst_r, dst_c
            )
        moved_formulas = {(r, c): f for _sh, r, c, inside, f in moved_cells if inside}

        for rep_r in range(src_rows * down):
            for rep_c in range(src_cols * across):
                dr, dc = rep_r % src_rows, rep_c % src_cols
                tdr, tdc = (rep_c, rep_r) if transpose else (rep_r, rep_c)
                tr, tc = dst_r + tdr, dst_c + tdc
                if tr >= MAX_ROWS or tc >= MAX_COLS:
                    continue
                if repeated and self.is_row_filter_hidden(tr, canonical_dst):
                    continue
                src_entry = src_cells.get((dr, dc))
                src_raw = str(src_entry.get("raw", "")) if src_entry else ""
                if src_raw.startswith("="):
                    src_raw = moved_formulas.get((sr0 + dr, sc0 + dc), src_raw)
                src_val = src_entry.get("value") if src_entry else None
                src_disp = str(src_entry.get("display", "")) if src_entry else ""
                src_kind = str(src_entry.get("kind", "empty")) if src_entry else "empty"
                src_sid = int(src_entry.get("style_id", 0)) if src_entry else 0
                is_spill_child = bool(src_entry.get("spill_child", False)) if src_entry else False
                src_cmt = src_entry.get("comment") if src_entry else None
                src_cmt_author = src_entry.get("comment_author") if src_entry else None
                src_hl = src_entry.get("hyperlink") if src_entry else None

                is_blank_val = (src_raw == "") and not is_spill_child

                if paste_mode == "link":
                    if not (skip_blanks and is_blank_val):
                        sr_abs = row_list[dr]
                        sc_abs = sc0 + dc
                        edits.append(
                            (tr, tc, f"={link_prefix}${col_to_letters(sc_abs)}${sr_abs + 1}")
                        )
                    continue

                if paste_mode in (
                    "all",
                    "all_except_borders",
                    "formulas",
                    "formulas_numfmt",
                    "values",
                    "values_numfmt",
                ):
                    if operation != "none":
                        if (
                            isinstance(src_val, (int, float))
                            and not isinstance(src_val, bool)
                            and math.isfinite(float(src_val))
                        ):
                            cur_val = self._wb.get_cell_value(canonical_dst, tr, tc)
                            base = (
                                0.0
                                if cur_val is None
                                else (
                                    float(cur_val)
                                    if isinstance(cur_val, (int, float))
                                    and not isinstance(cur_val, bool)
                                    and math.isfinite(float(cur_val))
                                    else None
                                )
                            )
                            if base is not None:
                                s_num = float(src_val)
                                if operation == "add":
                                    edits.append((tr, tc, self._format_arithmetic_result(base + s_num)))
                                elif operation == "subtract":
                                    edits.append((tr, tc, self._format_arithmetic_result(base - s_num)))
                                elif operation == "multiply":
                                    edits.append((tr, tc, self._format_arithmetic_result(base * s_num)))
                                elif operation == "divide":
                                    if s_num == 0.0:
                                        edits.append((tr, tc, "#DIV/0!"))
                                    else:
                                        edits.append((tr, tc, self._format_arithmetic_result(base / s_num)))
                    elif is_blank_val:
                        if not skip_blanks and not is_spill_child:
                            edits.append((tr, tc, ""))
                    elif paste_mode in ("values", "values_numfmt"):
                        edits.append((tr, tc, self._scalar_value_to_input(src_val, src_kind, src_disp)))
                    else:
                        if src_raw.startswith("=") and not (
                            is_cut and same_bridge and paste_mode == "all"
                        ):
                            shifted = core_shift_formula(src_raw, tr - row_list[dr], tc - (sc0 + dc))
                            edits.append((tr, tc, shifted))
                        else:
                            edits.append((tr, tc, src_raw))

                if paste_mode in ("all", "all_except_borders", "formats"):
                    if not (skip_blanks and is_blank_val and src_sid == 0):
                        if src_sid != 0 or _eff_dst_sid(tr, tc) != 0:
                            style_coords.setdefault(src_sid, []).append((tr, tc))
                elif paste_mode in ("values_numfmt", "formulas_numfmt"):
                    if not (skip_blanks and is_blank_val and src_sid == 0):
                        src_style_raw = styles_map.get(src_sid)
                        if src_style_raw is None and same_bridge:
                            src_style_raw = self._wb.get_style_json_by_id(src_sid)
                        src_style = (
                            json.loads(src_style_raw)
                            if isinstance(src_style_raw, str)
                            else (src_style_raw or {})
                        )
                        nf = str((src_style or {}).get("num_format") or "General")
                        dst_sid = _eff_dst_sid(tr, tc)
                        dst_style_raw = self._wb.get_style_json_by_id(dst_sid) if dst_sid != 0 else None
                        dst_style = (
                            json.loads(dst_style_raw)
                            if isinstance(dst_style_raw, str)
                            else (dst_style_raw or {})
                        )
                        dst_nf = str((dst_style or {}).get("num_format") or "General")
                        if nf != dst_nf:
                            numfmt_coords.setdefault(nf, []).append((tr, tc))

                if paste_mode in ("all", "all_except_borders", "comments"):
                    if src_cmt is not None:
                        comment_ops.append((tr, tc, str(src_cmt), src_cmt_author))
                    elif paste_mode in ("all", "all_except_borders") and not skip_blanks:
                        comment_ops.append((tr, tc, None, None))

                if paste_mode in ("all", "all_except_borders"):
                    if operation == "none" and src_entry and src_entry.get("runs"):
                        rich_ops.append((tr, tc, src_entry["runs"]))
                    if src_hl is not None:
                        hyperlink_ops.append((tr, tc, src_hl))
                    elif not skip_blanks:
                        hyperlink_ops.append((tr, tc, None))

        with self.undo_group(label):
            if edits:
                self.set_range_inputs(edits, sheet=canonical_dst)
            for sid, coords in style_coords.items():
                style_dict = styles_map.get(sid)
                if style_dict is None:
                    style_dict = self._wb.get_style_json_by_id(sid)
                style_payload: dict[str, Any] | str = style_dict
                if paste_mode == "all_except_borders":
                    parsed_st = (
                        json.loads(style_dict)
                        if isinstance(style_dict, str)
                        else dict(style_dict)
                    )
                    parsed_st.pop("borders", None)
                    style_payload = parsed_st
                self.apply_style_ranges(
                    coalesce_coords_to_ranges(coords, exact_threshold=0),
                    style_payload,
                    sheet=canonical_dst,
                )
            for nf, coords in numfmt_coords.items():
                self.apply_style_ranges(
                    coalesce_coords_to_ranges(coords, exact_threshold=0),
                    {"num_format": nf},
                    sheet=canonical_dst,
                )
            # After the styles: a font given to a whole cell also changes its single characters.
            self.set_rich_texts(rich_ops, sheet=canonical_dst)
            for tr, tc, c_text, c_auth in comment_ops:
                if c_text is not None:
                    self.set_comment(tr, tc, c_text, author=c_auth, sheet=canonical_dst)
                elif self.get_cell_comment(tr, tc, sheet=canonical_dst) is not None:
                    self.delete_comment(tr, tc, sheet=canonical_dst)
            for tr, tc, hl_dict in hyperlink_ops:
                if hl_dict is not None:
                    self.set_cell_hyperlink(
                        tr,
                        tc,
                        target=str(hl_dict.get("target") or ""),
                        location=hl_dict.get("location"),
                        display=hl_dict.get("display"),
                        tooltip=hl_dict.get("tooltip"),
                        sheet=canonical_dst,
                    )
                elif self._wb.get_cell_hyperlink_info(canonical_dst, tr, tc) is not None:
                    self.remove_cell_hyperlink(tr, tc, sheet=canonical_dst)

            if (
                is_cut
                and same_bridge
                and clear_cut_source
                and paste_mode == "all"
                and operation == "none"
            ):
                same_sheet = src_sheet.lower() == canonical_dst.lower()
                clear_edits: list[tuple[int, int, str]] = []
                clear_style_coords: list[tuple[int, int]] = []
                for dr in range(src_rows):
                    for dc in range(src_cols):
                        sr, sc = sr0 + dr, sc0 + dc
                        if same_sheet and dst_r <= sr <= dr_max and dst_c <= sc <= dc_max:
                            continue
                        src_entry = src_cells.get((dr, dc))
                        if src_entry is None:
                            continue
                        if src_entry.get("raw", "") or src_entry.get("spill_child"):
                            clear_edits.append((sr, sc, ""))
                        if int(src_entry.get("style_id", 0)) != 0:
                            clear_style_coords.append((sr, sc))
                        if src_entry.get("comment") is not None:
                            self.delete_comment(sr, sc, sheet=src_sheet)
                        if src_entry.get("hyperlink") is not None:
                            self.remove_cell_hyperlink(sr, sc, sheet=src_sheet)
                if clear_edits:
                    self.set_range_inputs(clear_edits, sheet=src_sheet)
                if clear_style_coords:
                    self.apply_style_ranges(
                        coalesce_coords_to_ranges(clear_style_coords, exact_threshold=0),
                        self._wb.get_style_json_by_id(0),
                        sheet=src_sheet,
                    )
            # Formulas and names that used the moved cells follow them, as in Excel.
            followers: dict[str, list[tuple[int, int, str]]] = {}
            for sh, r, c, inside, formula in moved_cells:
                overwritten = (
                    sh.lower() == canonical_dst.lower()
                    and dst_r <= r <= dr_max
                    and dst_c <= c <= dc_max
                )
                if not inside and not overwritten:
                    followers.setdefault(sh, []).append((r, c, formula))
            for sh, sheet_edits in followers.items():
                self.set_range_inputs(sheet_edits, sheet=sh)
            if moved_names:
                info = {
                    (str(d["name"]).lower(), str(d.get("scope") or "").lower()): d
                    for d in self.list_defined_names_detailed()
                }
                for name, scope, ref in moved_names:
                    old = info.get((name.lower(), (scope or "").lower()), {})
                    self.set_defined_name(
                        name, ref, scope, str(old.get("comment") or ""), old.get("hidden")
                    )

        return (dst_r, dst_c, dr_max, dc_max)

    # ---- File I/O, CSV / TSV & Text-to-Columns ----

    def _reset_view_and_emit(
        self,
        *,
        file_path: str | None,
        dirty: bool = False,
        record_recent: bool = True,
        reset_read_only: bool = True,
        preserve_view_state: bool = False,
    ) -> None:
        if reset_read_only:
            self.set_read_only(False)
        names = self._wb.sheet_names()
        prev_sheet = self._active_sheet
        prev_cell = self._active_cell
        prev_sel = list(self._selection_ranges)
        if preserve_view_state and prev_sheet in names:
            self._active_sheet = prev_sheet
            self._active_cell = prev_cell
            self._selection_ranges = prev_sel or [(prev_cell[0], prev_cell[1], prev_cell[0], prev_cell[1])]
        else:
            self._active_sheet = names[0] if names else "Sheet1"
            self._active_cell = (0, 0)
            self._selection_ranges = [(0, 0, 0, 0)]
            self._sheet_view_state.clear()
        self._sheet_redo_metadata.clear()
        self._traced_precedent_cells.clear()
        self._traced_dependent_cells.clear()
        was_show = self._show_formulas
        self._show_formulas = False
        self._circle_invalid_data = False
        self._undo_cursor = 0
        self._set_file_path(file_path, record_recent=record_recent)
        self._set_dirty(dirty)
        self._preserving_view_state = bool(preserve_view_state)
        try:
            self.workbook_reset.emit()
        finally:
            self._preserving_view_state = False
        if was_show:
            self.show_formulas_changed.emit(False)
        self.circle_invalid_changed.emit(False)
        self.defined_names_changed.emit()
        self.audit_arrows_changed.emit()
        self.tables_changed.emit(self._active_sheet)
        self.filters_changed.emit(self._active_sheet)
        self.cf_rules_changed.emit(self._active_sheet)
        self.validation_changed.emit(self._active_sheet)
        self.outline_changed.emit(self._active_sheet)
        self.drawings_changed.emit(self._active_sheet)
        self.comments_changed.emit(self._active_sheet)
        self.ink_changed.emit(self._active_sheet)
        self.track_changes_changed.emit()
        self.hyperlinks_changed.emit(self._active_sheet)
        self.charts_changed.emit(self._active_sheet)
        for ch in self._wb.list_charts(None):
            sh = ch.get("sheet")
            if sh and sh != self._active_sheet:
                self.charts_changed.emit(sh)
        self.pivots_changed.emit(self._active_sheet)
        for sh in sorted(self._pivot_sheet_names()):
            if sh != self._active_sheet:
                self.pivots_changed.emit(sh)
        self.sparklines_changed.emit(self._active_sheet)
        for sh in sorted(self._sparkline_sheet_names()):
            if sh != self._active_sheet:
                self.sparklines_changed.emit(sh)
        self.sheets_modified.emit()
        self.sheet_changed.emit(self._active_sheet)
        self.selection_changed.emit()
        self.options_changed.emit()
        self.dimensions_changed.emit(self._active_sheet)
        self.style_changed.emit(self._active_sheet)
        self.freeze_panes_changed.emit(self._active_sheet)
        self.split_panes_changed.emit(self._active_sheet)
        self.page_setup_changed.emit(self._active_sheet)
        self.view_mode_changed.emit(self._active_sheet)
        self.custom_views_changed.emit()
        self.protection_changed.emit(self._active_sheet)
        self.external_webservice_changed.emit(self.external_webservice_enabled)
        self.range_committed.emit(self._active_sheet)
        self.cells_changed.emit(self._active_sheet)
        self.undo_state_changed.emit(self.can_undo(), self.can_redo())
        self.vba_changed.emit()
        self.xll_addins_changed.emit()

    def new_workbook(self) -> None:
        """Replace the active workbook with a clean blank ``Sheet1`` workbook."""
        was_rec = self._wb.is_macro_recording()
        self._wb = self._blank_workbook()
        self._install_web_fetch_callback()
        self._external_webservice_enabled = False
        self._last_csv_encoding = None
        self._last_csv_delimiter = None
        self._encryption_password = None
        self.set_trusted_macros(False)
        self._reset_view_and_emit(file_path=None, dirty=False)
        if was_rec:
            self.macro_recording_changed.emit(False)

    def new_from_template(self, template: str | Path, *, trusted_macros: bool = False) -> None:
        """Create a fresh unsaved workbook from a built-in template id or ``.xltx``/``.xltm`` file."""
        raw = str(template).strip()
        key = raw.lower().replace(" ", "_")
        if key in ("monthly_budget", "invoice_tracker"):
            self.new_workbook()
            tpl_sheet = "Monthly Budget" if key == "monthly_budget" else "Invoice Tracker"
            self._wb.rename_sheet("Sheet1", tpl_sheet)
            if key == "monthly_budget":
                rows: list[tuple[int, int, str]] = [
                    (0, 0, "Monthly Budget"),
                    (1, 0, "Category"),
                    (1, 1, "Planned"),
                    (1, 2, "Actual"),
                    (1, 3, "Variance"),
                    (2, 0, "Salary & Income"),
                    (2, 1, "5000"),
                    (2, 2, "5200"),
                    (2, 3, "=C3-B3"),
                    (3, 0, "Housing"),
                    (3, 1, "1500"),
                    (3, 2, "1500"),
                    (3, 3, "=C4-B4"),
                    (4, 0, "Utilities & Groceries"),
                    (4, 1, "650"),
                    (4, 2, "610"),
                    (4, 3, "=C5-B5"),
                    (5, 0, "Net Balance"),
                    (5, 1, "=B3-SUM(B4:B5)"),
                    (5, 2, "=C3-SUM(C4:C5)"),
                    (5, 3, "=C6-B6"),
                ]
                for r, c, val in rows:
                    self._wb.set_cell_input(tpl_sheet, r, c, val)
                self._wb.apply_style_range(
                    tpl_sheet, 0, 0, 0, 3, json.dumps({"font": {"bold": True, "size": 14.0}})
                )
                self._wb.apply_style_range(
                    tpl_sheet,
                    1,
                    0,
                    1,
                    3,
                    json.dumps({"font": {"bold": True}, "fill": {"pattern": "solid", "fg_rgb": 0xD9E1F2}}),
                )
                self._wb.apply_style_range(
                    tpl_sheet, 2, 1, 5, 3, json.dumps({"num_format": "$#,##0.00"})
                )
                self._wb.apply_style_range(
                    tpl_sheet, 5, 0, 5, 3, json.dumps({"font": {"bold": True}})
                )
            else:
                rows = [
                    (0, 0, "Invoice Tracker"),
                    (1, 0, "Invoice #"),
                    (1, 1, "Client"),
                    (1, 2, "Subtotal"),
                    (1, 3, "Tax (10%)"),
                    (1, 4, "Total"),
                    (2, 0, "INV-1001"),
                    (2, 1, "Contoso Ltd"),
                    (2, 2, "1200"),
                    (2, 3, "=C3*0.1"),
                    (2, 4, "=C3+D3"),
                    (3, 0, "INV-1002"),
                    (3, 1, "Northwind Traders"),
                    (3, 2, "850"),
                    (3, 3, "=C4*0.1"),
                    (3, 4, "=C4+D4"),
                    (4, 0, "Grand Total"),
                    (4, 2, "=SUM(C3:C4)"),
                    (4, 3, "=SUM(D3:D4)"),
                    (4, 4, "=SUM(E3:E4)"),
                ]
                for r, c, val in rows:
                    self._wb.set_cell_input(tpl_sheet, r, c, val)
                self._wb.apply_style_range(
                    tpl_sheet, 0, 0, 0, 4, json.dumps({"font": {"bold": True, "size": 14.0}})
                )
                self._wb.apply_style_range(
                    tpl_sheet,
                    1,
                    0,
                    1,
                    4,
                    json.dumps({"font": {"bold": True}, "fill": {"pattern": "solid", "fg_rgb": 0xE2EFDA}}),
                )
                self._wb.apply_style_range(
                    tpl_sheet, 2, 2, 4, 4, json.dumps({"num_format": "$#,##0.00"})
                )
                self._wb.apply_style_range(
                    tpl_sheet, 4, 0, 4, 4, json.dumps({"font": {"bold": True}})
                )
            self._wb.clear_undo()
            self._reset_view_and_emit(file_path=None, dirty=False)
            self.set_active_sheet(tpl_sheet)
            return

        was_rec = self._wb.is_macro_recording()
        path_str = str(template)
        self._wb.load_file(path_str)
        self._wb.set_source_path(None)
        if self._wb.formula_cell_count() > 0:
            self._wb.recalculate()
        self._install_web_fetch_callback()
        self.set_external_webservice_enabled(False, emit=False)
        self._last_csv_encoding = None
        self._last_csv_delimiter = None
        self._encryption_password = None
        self.set_trusted_macros(bool(trusted_macros))
        self._reset_view_and_emit(file_path=None, dirty=False)
        if was_rec:
            self.macro_recording_changed.emit(False)

    def load_xlsx(
        self,
        path: str | Path,
        *,
        password: str | None = None,
        trusted_macros: bool = False,
        enable_external_webservice: bool = False,
        record_recent: bool = True,
    ) -> None:
        """Load an Excel workbook (``.xlsx``, ``.xlsm``, ``.xlsb``, ``.xls``) into the bridge."""
        was_rec = self._wb.is_macro_recording()
        path_str = str(path)
        self._wb.load_file(path_str, password=password)
        self._install_web_fetch_callback()
        self._last_csv_encoding = None
        self._last_csv_delimiter = None
        self._encryption_password = password if password else None
        self.set_trusted_macros(bool(trusted_macros))
        self.set_external_webservice_enabled(bool(enable_external_webservice), emit=False)
        self._reset_view_and_emit(file_path=path_str, dirty=False, record_recent=record_recent)
        if was_rec:
            self.macro_recording_changed.emit(False)
        self._vba_enable_events = True
        self._maybe_fire_workbook_open()

    def load_workbook(
        self,
        path: str | Path,
        *,
        password: str | None = None,
        trusted_macros: bool = False,
        enable_external_webservice: bool = False,
        record_recent: bool = True,
    ) -> None:
        """Load an Excel workbook (``.xlsx``, ``.xlsm``, ``.xlsb``, ``.xls``) into the bridge."""
        self.load_xlsx(
            path,
            password=password,
            trusted_macros=trusted_macros,
            enable_external_webservice=enable_external_webservice,
            record_recent=record_recent,
        )

    def load_workbook_bytes(
        self,
        data: bytes,
        *,
        file_path: str | None | object = _UNSET,
        encryption_password: str | None | object = _UNSET,
        password: str | None = None,
        trusted_macros: bool | None = None,
        enable_external_webservice: bool | None = None,
        preserve_view_state: bool = True,
        reset_read_only: bool = False,
        dirty: bool = False,
    ) -> None:
        """Replace in-memory workbook from serialized ``.xlsx`` bytes while optionally preserving path/password/view."""
        was_rec = self._wb.is_macro_recording()
        target_path = self._current_file_path if file_path is _UNSET else (None if file_path is None else str(file_path))
        keep_pw = self._encryption_password if encryption_password is _UNSET else (None if not encryption_password else str(encryption_password))
        self._wb = PyWorkbook.from_file_bytes(bytes(data), password=password)
        if target_path:
            self._wb.set_source_path(target_path)
        if self._wb.formula_cell_count() > 0:
            self._wb.recalculate()
        self._install_web_fetch_callback()
        self._last_csv_encoding = None
        self._last_csv_delimiter = None
        self._encryption_password = keep_pw
        if trusted_macros is not None:
            self.set_trusted_macros(bool(trusted_macros))
        if enable_external_webservice is not None:
            self.set_external_webservice_enabled(bool(enable_external_webservice), emit=False)
        self._reset_view_and_emit(
            file_path=target_path,
            dirty=bool(dirty),
            record_recent=False,
            reset_read_only=reset_read_only,
            preserve_view_state=preserve_view_state,
        )
        if was_rec:
            self.macro_recording_changed.emit(False)

    def save_xlsx_bytes(self, *, password: Any = None) -> bytes:
        """Serialize the current workbook state as in-memory ``.xlsx`` bytes."""
        eff_pw = self._resolve_effective_password(password)
        return bytes(self._wb.save_xlsx_bytes(password=eff_pw))

    def save_file_atomic(
        self,
        path: str | Path | None = None,
        *,
        password: Any = _UNSET,
        encoding: str | None = None,
        delimiter: str | None = None,
    ) -> str:
        """Atomically save to ``path`` using a same-directory temp file + ``os.replace``."""
        target = str(path) if path is not None else self._current_file_path
        if not target:
            raise ValueError("No file path specified for save_file_atomic")
        p = Path(target)
        suffix = p.suffix.lower()
        if suffix in (".csv", ".tsv", ".txt"):
            return self.save_file(p, password=password, encoding=encoding, delimiter=delimiter)
        eff_pw = self._resolve_effective_password(password)
        self._check_before_save(str(p))
        if suffix not in (".xls", ".xlsb", ".ods") and self._is_dirty and self._wb.inspect_document().get("xml_signatures_count", 0) > 0:
            self._wb.strip_xml_signatures_cache()
        tmp_path = p.with_name(f".~tmp_{uuid.uuid4().hex[:8]}_{p.name}")
        p.parent.mkdir(parents=True, exist_ok=True)
        try:
            self._wb.save_file(str(tmp_path), password=eff_pw)
            os.replace(tmp_path, p)
        finally:
            if tmp_path.exists():
                try:
                    tmp_path.unlink()
                except OSError:
                    pass
        self._wb.set_source_path(str(p))
        return self._finalize_saved_state(str(p), eff_pw)

    def _resolve_effective_password(self, password: Any) -> str | None:
        if password is _UNSET:
            return self._encryption_password
        if password is None or password == "":
            return None
        return str(password)

    def _finalize_saved_state(self, target: str, eff_pw: str | None) -> str:
        self._encryption_password = eff_pw
        self._undo_cursor = 0
        self._set_file_path(target)
        self._set_dirty(False)
        if self._wb.formula_cell_count() > 0:
            self._wb.recalculate()
            self.range_committed.emit(self._active_sheet)
            self.cells_changed.emit(self._active_sheet)
        return target

    def save_xlsx(
        self,
        path: str | Path | None = None,
        *,
        password: Any = _UNSET,
    ) -> str:
        """Save the workbook as ``.xlsx``/``.xlsm`` and clear the dirty flag."""
        target = str(path) if path is not None else self._current_file_path
        if not target:
            raise ValueError("No file path specified for save_xlsx")
        if Path(target).suffix.lower() in (".xls", ".xlsb", ".ods"):
            raise ValueError(
                "Legacy .xls/.xlsb workbooks require save_xls/save_xlsb/save_file; specify an .xlsx/.xlsm destination for save_xlsx."
            )
        eff_pw = self._resolve_effective_password(password)
        self._check_before_save(target)
        if self._is_dirty and self._wb.inspect_document().get("xml_signatures_count", 0) > 0:
            self._wb.strip_xml_signatures_cache()
        self._wb.save_xlsx(target, password=eff_pw)
        return self._finalize_saved_state(target, eff_pw)

    def export_autorecover_snapshot(self, path: str | Path) -> str:
        """Write a recovery copy to ``path`` without mutating dirty flag, file path, or MRU."""
        target = str(path)
        prev_source = self._wb.source_path()
        try:
            self._wb.save_xlsx(target, password=self._encryption_password)
        finally:
            self._wb.set_source_path(prev_source)
        return target

    def mark_recovered_state(self, source_path: str | None) -> None:
        """Restore source association on a recovered workbook without polluting Recent Files."""
        self._wb.set_source_path(source_path)
        self._set_file_path(source_path, record_recent=False)
        self._set_dirty(True)

    def save_xls(
        self,
        path: str | Path | None = None,
        *,
        password: Any = _UNSET,
    ) -> str:
        """Save the workbook natively as ``.xls`` (BIFF8 OLE2) and clear the dirty flag."""
        target = str(path) if path is not None else self._current_file_path
        if not target:
            raise ValueError("No file path specified for save_xls")
        eff_pw = self._resolve_effective_password(password)
        self._check_before_save(target)
        self._wb.save_xls(target, password=eff_pw)
        return self._finalize_saved_state(target, eff_pw)

    def save_xlsb(
        self,
        path: str | Path | None = None,
        *,
        password: Any = _UNSET,
    ) -> str:
        """Save the workbook natively as ``.xlsb`` (BIFF12 ZIP/OffCrypto) and clear the dirty flag."""
        target = str(path) if path is not None else self._current_file_path
        if not target:
            raise ValueError("No file path specified for save_xlsb")
        eff_pw = self._resolve_effective_password(password)
        self._check_before_save(target)
        self._wb.save_xlsb(target, password=eff_pw)
        return self._finalize_saved_state(target, eff_pw)

    def save_ods(
        self,
        path: str | Path | None = None,
    ) -> str:
        """Save the workbook natively as OpenDocument Spreadsheet (``.ods``) and clear the dirty flag."""
        target = str(path) if path is not None else self._current_file_path
        if not target:
            raise ValueError("No file path specified for save_ods")
        self._check_before_save(target)
        self._wb.save_ods(target)
        return self._finalize_saved_state(target, None)

    def open_file(
        self,
        path: str | Path,
        *,
        password: str | None = None,
        encoding: str | None = None,
        delimiter: str | None = None,
        enable_external_webservice: bool = False,
    ) -> None:
        """Open a ``.xlsx``/``.xlsm``/``.xlsb``/``.xls``/``.csv``/``.tsv`` file with optional password."""
        p = Path(path)
        suffix = p.suffix.lower()
        if suffix in (".csv", ".tsv", ".txt"):
            enc = encoding if encoding is not None else "auto"
            delim = (
                delimiter
                if delimiter is not None
                else ("\t" if suffix == ".tsv" else None)
            )
            self.import_csv(p, encoding=enc, delimiter=delim)
        else:
            self.load_workbook(
                p,
                password=password,
                enable_external_webservice=enable_external_webservice,
            )

    def save_file(
        self,
        path: str | Path | None = None,
        *,
        password: Any = _UNSET,
        encoding: str | None = None,
        delimiter: str | None = None,
    ) -> str:
        """Save the workbook to ``path`` (or current file) in ``.xlsx``, ``.xlsm``, ``.xlsb``, ``.xls``, ``.csv``, or ``.tsv``."""
        target = str(path) if path is not None else self._current_file_path
        if not target:
            raise ValueError("No file path specified for save_file")
        p = Path(target)
        suffix = p.suffix.lower()
        if suffix == ".xls":
            return self.save_xls(p, password=password)
        if suffix == ".xlsb":
            return self.save_xlsb(p, password=password)
        if suffix == ".ods":
            return self.save_ods(p)
        if suffix in (".csv", ".tsv", ".txt"):
            self._encryption_password = None
            return self.export_csv(
                p,
                encoding=encoding,
                delimiter=delimiter,
                update_path=True,
            )
        if suffix not in OOXML_SUFFIXES:
            raise ValueError(
                tr(
                    f"HMS-ECELL không ghi được loại tệp '{suffix or p.name}'. Hãy lưu thành .xlsx.",
                    f"HMS-ECELL cannot write '{suffix or p.name}' files. Save as .xlsx instead.",
                    f"HMS-ECELL은 '{suffix or p.name}' 형식으로 저장할 수 없습니다. .xlsx로 저장하세요.",
                )
            )
        return self.save_xlsx(p, password=password)

    def get_custom_part(self, part_path: str) -> bytes | None:
        """Return raw bytes for an OOXML package part such as ``customXml/item1.xml``."""
        raw = self._wb.get_custom_part(part_path)
        return bytes(raw) if raw is not None else None

    def set_custom_part(
        self,
        part_path: str,
        data: bytes | bytearray,
        *,
        content_type: str | None = None,
        workbook_rel_type: str | None = None,
    ) -> None:
        """Create or update an auxiliary OOXML part and mark workbook dirty."""
        self._wb.set_custom_part(
            part_path,
            bytes(data),
            content_type=content_type,
            workbook_rel_type=workbook_rel_type,
        )
        self._record_undoable_mutation()
        self._emit_undo_state()

    def remove_custom_part(self, part_path: str) -> bool:
        """Delete an auxiliary OOXML part if present."""
        removed = bool(self._wb.remove_custom_part(part_path))
        if removed:
            self._record_undoable_mutation()
            self._emit_undo_state()
        return removed

    def list_custom_parts(self) -> list[str]:
        """List stored OOXML archive part paths."""
        return list(self._wb.list_custom_parts())

    def detect_csv_metadata(
        self,
        data: bytes,
        *,
        preview_rows: int = 20,
    ) -> tuple[str, str, list[list[str]]]:
        """Auto-detect CSV encoding, delimiter, and parsed preview rows."""
        return self._wb.detect_csv_metadata(data, int(preview_rows))

    def preview_csv_bytes(
        self,
        data: bytes,
        *,
        encoding: str = "auto",
        delimiter: str | None = None,
        max_rows: int = 20,
    ) -> tuple[str, str, list[list[str]]]:
        """Preview raw CSV bytes with explicit or auto-detected encoding/delimiter."""
        return self._wb.preview_csv_bytes(
            data,
            encoding=encoding,
            delimiter=delimiter,
            max_rows=int(max_rows),
        )

    def import_csv(
        self,
        path: str | Path,
        *,
        encoding: str = "auto",
        delimiter: str | None = None,
        sheet: str | None = None,
    ) -> tuple[str, str, int, int]:
        """Import a CSV/TSV file into a clean workbook (or specified ``sheet``)."""
        path_str = str(path)
        enc, delim, rows, cols = self._wb.import_csv_path(
            path_str,
            encoding=encoding,
            delimiter=delimiter,
            sheet=sheet,
        )
        self._last_csv_encoding = enc
        self._last_csv_delimiter = delim
        if sheet is None:
            self._encryption_password = None
            self._wb.set_source_path(path_str)
            self._install_web_fetch_callback()
            self.set_external_webservice_enabled(False, emit=False)
            self._reset_view_and_emit(file_path=path_str, dirty=False)
        else:
            canonical = self._find_canonical_sheet(sheet) or sheet
            self._record_non_undoable_mutation()
            self.sheets_modified.emit()
            if canonical != self._active_sheet:
                self.set_active_sheet(canonical)
            self.dimensions_changed.emit(canonical)
            self.style_changed.emit(canonical)
            self.range_committed.emit(canonical)
            self.cells_changed.emit(canonical)
            self._emit_charts_if_present(canonical)
            self._emit_undo_state()
        return enc, delim, rows, cols

    def import_csv_bytes(
        self,
        data: bytes,
        *,
        encoding: str = "auto",
        delimiter: str | None = None,
        sheet: str | None = None,
        file_path: str | None = None,
    ) -> tuple[str, str, int, int]:
        """Import raw CSV/TSV bytes into a clean workbook (or specified ``sheet``)."""
        enc, delim, rows, cols = self._wb.import_csv_bytes(
            data,
            encoding=encoding,
            delimiter=delimiter,
            sheet=sheet,
        )
        self._last_csv_encoding = enc
        self._last_csv_delimiter = delim
        if sheet is None:
            self._encryption_password = None
            self._wb.set_source_path(file_path)
            self._install_web_fetch_callback()
            self.set_external_webservice_enabled(False, emit=False)
            self._reset_view_and_emit(file_path=file_path, dirty=False)
        else:
            canonical = self._find_canonical_sheet(sheet) or sheet
            self._record_non_undoable_mutation()
            self.sheets_modified.emit()
            if canonical != self._active_sheet:
                self.set_active_sheet(canonical)
            self.dimensions_changed.emit(canonical)
            self.style_changed.emit(canonical)
            self.range_committed.emit(canonical)
            self.cells_changed.emit(canonical)
            self._emit_charts_if_present(canonical)
            self._emit_undo_state()
        return enc, delim, rows, cols

    def export_csv(
        self,
        path: str | Path,
        *,
        sheet: str | None = None,
        encoding: str | None = None,
        delimiter: str | None = None,
        update_path: bool = False,
    ) -> str:
        """Export the active (or named) worksheet to a CSV/TSV file."""
        path_str = str(path)
        target_sheet = sheet if sheet is not None else self._active_sheet
        eff_enc = encoding or self._last_csv_encoding or "utf-8"
        if delimiter is not None:
            eff_delim = delimiter
        elif Path(path_str).suffix.lower() == ".tsv" or (
            Path(path_str).suffix.lower() == ".txt" and self._last_csv_delimiter is None
        ):
            eff_delim = "\t"
        else:
            eff_delim = self._last_csv_delimiter or ","
        self._wb.export_csv_path(
            target_sheet,
            path_str,
            encoding=eff_enc,
            delimiter=eff_delim,
        )
        if update_path:
            self._undo_cursor = 0
            self._wb.set_source_path(path_str)
            self._set_file_path(path_str)
            self._set_dirty(False)
            if self._wb.formula_cell_count() > 0:
                self._wb.recalculate()
                self.range_committed.emit(self._active_sheet)
                self.cells_changed.emit(self._active_sheet)
        return path_str

    def preview_text_to_columns(
        self,
        samples: list[str],
        *,
        mode: str = "delimited",
        delimiters: str = ",",
        consecutive_delims_as_one: bool = False,
        text_qualifier: str | None = '"',
        split_widths: list[int] | None = None,
        break_positions: list[int] | None = None,
    ) -> list[list[str]]:
        """Preview Text-to-Columns splits using the Rust splitting engine."""
        if mode == "fixed":
            widths = (
                list(split_widths)
                if split_widths is not None
                else break_positions_to_widths(break_positions or [])
            )
            return self._wb.preview_text_to_columns_fixed(samples, widths)
        return self._wb.preview_text_to_columns_delimited(
            samples,
            delimiters=delimiters,
            consecutive_delims_as_one=bool(consecutive_delims_as_one),
            text_qualifier=text_qualifier,
        )

    def text_to_columns(
        self,
        r0: int,
        c0: int,
        r1: int,
        *,
        mode: str = "delimited",
        delimiters: str = ",",
        consecutive_delims_as_one: bool = False,
        text_qualifier: str | None = '"',
        split_widths: list[int] | None = None,
        break_positions: list[int] | None = None,
        dest_col: int | None = None,
        sheet: str | None = None,
    ) -> tuple[int, int, int, int]:
        """Atomically split ``[r0..=r1, c0]`` across columns via one undoable command."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        nr0, nr1 = min(int(r0), int(r1)), max(int(r0), int(r1))
        src_col = int(c0)
        start_col = int(dest_col) if dest_col is not None else src_col

        widths: list[int] | None = None
        if mode == "fixed":
            widths = (
                list(split_widths)
                if split_widths is not None
                else break_positions_to_widths(break_positions or [])
            )

        samples = [
            disp
            for _, _, disp, _ in self._wb.iter_non_empty_cells(
                target_sheet, nr0, src_col, nr1, src_col
            )
        ]

        if mode == "fixed":
            assert widths is not None
            changed = self._wb.text_to_columns_fixed(
                target_sheet,
                nr0,
                src_col,
                nr1,
                widths,
                dest_col=dest_col,
            )
        else:
            changed = self._wb.text_to_columns_delimited(
                target_sheet,
                nr0,
                src_col,
                nr1,
                delimiters=delimiters,
                consecutive_delims_as_one=bool(consecutive_delims_as_one),
                text_qualifier=text_qualifier,
                dest_col=dest_col,
            )

        if not changed:
            return (nr0, start_col, nr1, start_col)

        preview = self.preview_text_to_columns(
            samples,
            mode=mode,
            delimiters=delimiters,
            consecutive_delims_as_one=consecutive_delims_as_one,
            text_qualifier=text_qualifier,
            split_widths=widths,
        )
        max_cols = max((len(row) for row in preview), default=1)
        end_col = start_col + max(1, max_cols) - 1

        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.range_committed.emit(canonical)
        self.cells_changed.emit(canonical)
        self.style_changed.emit(canonical)
        self.dimensions_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()
        return (nr0, start_col, nr1, end_col)

    def _emit_table_mutation(self, target_sheet: str) -> None:
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.cells_changed.emit(canonical)
        self.style_changed.emit(canonical)
        self.tables_changed.emit(canonical)
        self.filters_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()

    def create_table(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        *,
        name: str | None = None,
        has_headers: bool = True,
        style_name: str | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Create an Excel Table (Ctrl+T) on ``sheet`` (defaults to active sheet)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        tbl = self._wb.create_table(
            target_sheet,
            int(r0),
            int(c0),
            int(r1),
            int(c1),
            name=name,
            has_headers=bool(has_headers),
            style_name=style_name,
        )
        self._emit_table_mutation(target_sheet)
        return tbl

    def delete_table(self, table_name: str, *, sheet: str | None = None) -> None:
        """Convert an Excel Table back to a normal range, preserving cell values and styles."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.delete_table(target_sheet, table_name)
        self._emit_table_mutation(target_sheet)

    def list_tables(self, sheet: str | None = None) -> list[dict[str, Any]]:
        """List tables on ``sheet`` or across the whole workbook if ``sheet is None``."""
        return self._wb.list_tables(sheet)

    def get_table_at(
        self,
        row: int,
        col: int,
        sheet: str | None = None,
    ) -> dict[str, Any] | None:
        """Return the table metadata dict containing ``(row, col)``, or ``None``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_table_at(target_sheet, int(row), int(col))

    def detect_current_region(
        self,
        row: int | None = None,
        col: int | None = None,
        *,
        sheet: str | None = None,
    ) -> tuple[int, int, int, int] | None:
        """Detect contiguous non-empty ``CurrentRegion`` containing ``(row, col)`` (or active cell)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        r, c = (
            (int(row), int(col))
            if (row is not None and col is not None)
            else self._active_cell
        )
        return self._wb.detect_current_region(target_sheet, r, c)

    def effective_data_range(self) -> tuple[int, int, int, int]:
        """Resolve selection bounds, expanding 1x1 cells via Table, AutoFilter, or CurrentRegion."""
        r0, c0, r1, c1 = self.selection_range()
        if (r0, c0) == (r1, c1):
            tbl = self.get_table_at(r0, c0)
            if tbl is not None:
                tr0, tc0, tr1, tc1 = tbl["range"]
                if tbl.get("show_totals") and tr1 > tr0 + 1:
                    tr1 -= 1
                return tr0, tc0, tr1, tc1
            af = self.get_auto_filter_info()
            if af is not None:
                af_r0, af_c0, af_r1, af_c1 = af["range"]
                if af_r0 <= r0 <= af_r1 and af_c0 <= c0 <= af_c1:
                    return af_r0, af_c0, af_r1, af_c1
            region = self.detect_current_region(r0, c0)
            if region is not None:
                return region
        return r0, c0, r1, c1

    def update_table(
        self,
        table_name: str,
        *,
        new_name: str | None = None,
        style_name: str | None = None,
        show_totals: bool | None = None,
        show_headers: bool | None = None,
        show_first_column: bool | None = None,
        show_last_column: bool | None = None,
        show_row_stripes: bool | None = None,
        show_column_stripes: bool | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Update table properties (name, style, totals/headers rows, stripe/emphasis flags)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        tbl = self._wb.update_table(
            target_sheet,
            table_name,
            new_name=new_name,
            style_name=style_name,
            show_totals=show_totals,
            show_headers=show_headers,
            show_first_column=show_first_column,
            show_last_column=show_last_column,
            show_row_stripes=show_row_stripes,
            show_column_stripes=show_column_stripes,
        )
        self._emit_table_mutation(target_sheet)
        return tbl

    def resize_table(
        self,
        table_name: str,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        *,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Resize an Excel Table to ``(r0, c0)..=(r1, c1)``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        tbl = self._wb.resize_table(
            target_sheet,
            table_name,
            int(r0),
            int(c0),
            int(r1),
            int(c1),
        )
        self._emit_table_mutation(target_sheet)
        return tbl

    def set_table_column_total(
        self,
        table_name: str,
        column: int | str,
        calc: int | str,
        *,
        custom_formula: str | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Configure a column's Totals Row function (``XlTotalsCalculation`` code or name)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        tbl = self._wb.set_table_column_total(
            target_sheet,
            table_name,
            column,
            calc,
            custom_formula=custom_formula,
        )
        self._emit_table_mutation(target_sheet)
        return tbl

    def get_table_cell_visual(
        self,
        row: int,
        col: int,
        sheet: str | None = None,
    ) -> dict[str, Any] | None:
        """Resolve built-in table styling overlay for ``(row, col)`` on ``sheet``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_table_cell_visual(target_sheet, int(row), int(col))

    def get_table_style_palette(
        self,
        style_name: str = "TableStyleMedium2",
    ) -> dict[str, Any]:
        """Resolve a built-in table style palette using workbook theme accent colors."""
        return self._wb.get_table_style_palette(style_name)

    def set_row_hidden(
        self,
        row: int,
        hidden: bool,
        *,
        sheet: str | None = None,
    ) -> None:
        """Manually hide or unhide ``row`` (0-based) on ``sheet``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.set_row_hidden(target_sheet, int(row), bool(hidden))
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_non_undoable_mutation()
        self.dimensions_changed.emit(canonical)
        self.cells_changed.emit(canonical)
        self.tables_changed.emit(canonical)
        self._emit_charts_if_present(canonical)

    def is_row_hidden(
        self,
        row: int,
        sheet: str | None = None,
    ) -> bool:
        """Return whether ``row`` (0-based) is hidden manually or by AutoFilter."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.is_row_hidden(target_sheet, int(row))

    def is_row_manually_hidden(
        self,
        row: int,
        sheet: str | None = None,
    ) -> bool:
        """Return whether ``row`` (0-based) is manually hidden."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.is_row_manually_hidden(target_sheet, int(row))

    def is_row_filter_hidden(
        self,
        row: int,
        sheet: str | None = None,
    ) -> bool:
        """Return whether ``row`` (0-based) is hidden by AutoFilter."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.is_row_filter_hidden(target_sheet, int(row))

    def set_col_hidden(
        self,
        col: int,
        hidden: bool,
        *,
        sheet: str | None = None,
    ) -> None:
        """Manually hide or unhide ``col`` (0-based) on ``sheet``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.set_col_hidden(target_sheet, int(col), bool(hidden))
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_non_undoable_mutation()
        self.dimensions_changed.emit(canonical)
        self.cells_changed.emit(canonical)
        self.tables_changed.emit(canonical)
        self._emit_charts_if_present(canonical)

    def set_rows_hidden_range(
        self,
        start_row: int,
        end_row: int,
        hidden: bool,
        *,
        sheet: str | None = None,
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.set_rows_hidden_range(target_sheet, int(start_row), int(end_row), bool(hidden))
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_non_undoable_mutation()
        self.dimensions_changed.emit(canonical)
        self.cells_changed.emit(canonical)
        self.tables_changed.emit(canonical)
        self._emit_charts_if_present(canonical)

    def set_cols_hidden_range(
        self,
        start_col: int,
        end_col: int,
        hidden: bool,
        *,
        sheet: str | None = None,
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.set_cols_hidden_range(target_sheet, int(start_col), int(end_col), bool(hidden))
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_non_undoable_mutation()
        self.dimensions_changed.emit(canonical)
        self.cells_changed.emit(canonical)
        self.tables_changed.emit(canonical)
        self._emit_charts_if_present(canonical)

    def is_col_hidden(
        self,
        col: int,
        sheet: str | None = None,
    ) -> bool:
        """Return whether ``col`` (0-based) is hidden manually or by column outline."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.is_col_hidden(target_sheet, int(col))

    def next_visible_row(
        self,
        start_row: int,
        end_exclusive: int = MAX_ROWS,
        sheet: str | None = None,
    ) -> int | None:
        """Return the first non-hidden row ``>= start_row`` and ``< end_exclusive``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.next_visible_row(target_sheet, int(start_row), int(end_exclusive))

    def next_visible_col(
        self,
        start_col: int,
        end_exclusive: int = MAX_COLS,
        sheet: str | None = None,
    ) -> int | None:
        """Return the first non-hidden column ``>= start_col`` and ``< end_exclusive``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.next_visible_col(target_sheet, int(start_col), int(end_exclusive))

    def _emit_filter_mutation(self, target_sheet: str) -> None:
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.dimensions_changed.emit(canonical)
        self.cells_changed.emit(canonical)
        self.tables_changed.emit(canonical)
        self.filters_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()

    def _resolve_active_filter_table(
        self,
        target_sheet: str,
        table_name: str | None,
    ) -> str | None:
        if table_name is not None:
            return table_name
        tbl = self._wb.get_table_at(target_sheet, self._active_cell[0], self._active_cell[1])
        if tbl is not None:
            return tbl["name"]
        if self._wb.get_auto_filter_info(target_sheet) is not None:
            return None
        return None

    def toggle_auto_filter(
        self,
        r0: int | None = None,
        c0: int | None = None,
        r1: int | None = None,
        c1: int | None = None,
        *,
        enable: bool | None = None,
        table_name: str | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any] | None:
        """Toggle AutoFilter on a range, CurrentRegion around active cell, or Table."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        if r0 is None and table_name is None:
            sel = self._selection_ranges[0] if self._selection_ranges else (*self._active_cell, *self._active_cell)
            r0, c0, r1, c1 = sel
        info = self._wb.toggle_auto_filter(
            target_sheet,
            None if r0 is None else int(r0),
            None if c0 is None else int(c0),
            None if r1 is None else int(r1),
            None if c1 is None else int(c1),
            enable=enable,
            table_name=table_name,
        )
        self._emit_filter_mutation(target_sheet)
        return info

    def get_auto_filter_info(
        self,
        *,
        table_name: str | None = None,
        row: int | None = None,
        col: int | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any] | None:
        """Return active AutoFilter state dict for ``table_name``, cell ``(row, col)``, or ``sheet``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_auto_filter_info(
            target_sheet,
            table_name=table_name,
            row=row,
            col=col,
        )

    def get_column_filter_options(
        self,
        col_id: int | str,
        *,
        table_name: str | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Return unique values, Year/Month/Day tree, blank count, colors, and active rule for ``col_id``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        resolved_table = self._resolve_active_filter_table(target_sheet, table_name)
        return self._wb.get_column_filter_options(
            target_sheet,
            col_id,
            table_name=resolved_table,
        )

    def apply_column_filter(
        self,
        col_id: int | str,
        rule: dict[str, Any] | str,
        *,
        table_name: str | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any] | None:
        """Apply a column filter rule (values, custom, top10, dynamic, color) and sync hidden rows."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        resolved_table = self._resolve_active_filter_table(target_sheet, table_name)
        info = self._wb.apply_column_filter(
            target_sheet,
            col_id,
            rule,
            table_name=resolved_table,
        )
        self._emit_filter_mutation(target_sheet)
        return info

    def clear_column_filter(
        self,
        col_id: int | str,
        *,
        table_name: str | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any] | None:
        """Clear filter criteria from a single AutoFilter column."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        resolved_table = self._resolve_active_filter_table(target_sheet, table_name)
        info = self._wb.clear_column_filter(
            target_sheet,
            col_id,
            table_name=resolved_table,
        )
        self._emit_filter_mutation(target_sheet)
        return info

    def clear_auto_filter(
        self,
        *,
        table_name: str | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any] | None:
        """Clear all active AutoFilter column criteria while keeping filter dropdowns active."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        resolved_table = self._resolve_active_filter_table(target_sheet, table_name)
        info = self._wb.clear_auto_filter(target_sheet, table_name=resolved_table)
        self._emit_filter_mutation(target_sheet)
        return info

    def reapply_auto_filter(
        self,
        *,
        table_name: str | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any] | None:
        """Re-evaluate active AutoFilter rules against current cell values."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        resolved_table = self._resolve_active_filter_table(target_sheet, table_name)
        info = self._wb.reapply_auto_filter(target_sheet, table_name=resolved_table)
        self._emit_filter_mutation(target_sheet)
        return info

    def sort_range(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        keys: list[dict[str, Any]] | str,
        *,
        has_header: bool = True,
        case_sensitive: bool = False,
        sheet: str | None = None,
    ) -> None:
        """Execute an atomic multi-column sort preserving styles, formulas, comments, and hyperlinks."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.sort_range(
            target_sheet,
            int(r0),
            int(c0),
            int(r1),
            int(c1),
            keys,
            has_header=bool(has_header),
            case_sensitive=bool(case_sensitive),
        )
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.cells_changed.emit(canonical)
        self.style_changed.emit(canonical)
        self.dimensions_changed.emit(canonical)
        self.tables_changed.emit(canonical)
        self.filters_changed.emit(canonical)
        self.cf_rules_changed.emit(canonical)
        self.audit_arrows_changed.emit()
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()

    def _emit_cf_mutation(self, target_sheet: str) -> None:
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.cf_rules_changed.emit(canonical)
        self.cells_changed.emit(canonical)
        self.style_changed.emit(canonical)
        self._emit_undo_state()

    def intern_dxf(self, style: dict[str, Any] | str) -> int:
        """Intern a differential style (`DxfStyle`) into workbook `<dxfs>` and return its index."""
        return int(self._wb.intern_dxf(style))

    def get_dxf(self, dxf_id: int) -> dict[str, Any] | None:
        """Return differential style dictionary for `dxf_id`, or `None` if out of range."""
        return self._wb.get_dxf(int(dxf_id))

    def add_cf_rule(
        self,
        sqref: str | tuple[int, int, int, int] | list[Any],
        rule: dict[str, Any] | str,
        *,
        priority: int = 0,
        stop_if_true: bool = False,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Add an undoable Conditional Formatting rule to `sheet`."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        created = self._wb.add_cf_rule(
            target_sheet,
            sqref,
            rule,
            priority=int(priority),
            stop_if_true=bool(stop_if_true),
        )
        self._emit_cf_mutation(target_sheet)
        return created

    def update_cf_rule(
        self,
        rule_id: int,
        *,
        sqref: str | tuple[int, int, int, int] | list[Any] | None = None,
        rule: dict[str, Any] | str | None = None,
        priority: int | None = None,
        stop_if_true: bool | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Update an existing Conditional Formatting rule by `rule_id`."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        updated = self._wb.update_cf_rule(
            target_sheet,
            int(rule_id),
            sqref=sqref,
            rule=rule,
            priority=None if priority is None else int(priority),
            stop_if_true=stop_if_true,
        )
        self._emit_cf_mutation(target_sheet)
        return updated

    def delete_cf_rule(self, rule_id: int, sheet: str | None = None) -> None:
        """Delete a Conditional Formatting rule by `rule_id`."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.delete_cf_rule(target_sheet, int(rule_id))
        self._emit_cf_mutation(target_sheet)

    def list_cf_rules(self, sheet: str | None = None) -> list[dict[str, Any]]:
        """List all Conditional Formatting rules on `sheet`."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.list_cf_rules(target_sheet)

    def reorder_cf_rules(
        self,
        ordered_ids: list[int],
        sheet: str | None = None,
    ) -> list[dict[str, Any]]:
        """Reorder Conditional Formatting rules and reassign sequential `1..=N` priorities."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        reordered = self._wb.reorder_cf_rules(
            target_sheet, [int(rid) for rid in ordered_ids]
        )
        self._emit_cf_mutation(target_sheet)
        return reordered

    def clear_cf_rules(
        self,
        r0: int | None = None,
        c0: int | None = None,
        r1: int | None = None,
        c1: int | None = None,
        *,
        sheet: str | None = None,
    ) -> None:
        """Clear all CF rules on `sheet`, or strip/clip CF rules intersecting `(r0, c0)..(r1, c1)`."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.clear_cf_rules(
            target_sheet,
            None if r0 is None else int(r0),
            None if c0 is None else int(c0),
            None if r1 is None else int(r1),
            None if c1 is None else int(c1),
        )
        self._emit_cf_mutation(target_sheet)

    def evaluate_cf_viewport(
        self,
        vr0: int,
        vc0: int,
        vr1: int,
        vc1: int,
        sheet: str | None = None,
    ) -> dict[tuple[int, int], dict[str, Any]]:
        """Evaluate Conditional Formatting rules over the requested viewport."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.evaluate_cf_viewport(
            target_sheet, int(vr0), int(vc0), int(vr1), int(vc1)
        )

    # ------------------------------------------------------------------
    # Data Validation, Circle Invalid Data & Data Tools / Outlines
    # ------------------------------------------------------------------

    @property
    def circle_invalid_data(self) -> bool:
        """Return whether red invalid-data ovals are highlighted on the grid."""
        return self._circle_invalid_data

    def set_circle_invalid_data(self, enabled: bool) -> bool:
        """Set invalid-data circle display flag."""
        flag = bool(enabled)
        if flag != self._circle_invalid_data:
            self._circle_invalid_data = flag
            self.circle_invalid_changed.emit(flag)
        return self._circle_invalid_data

    def toggle_circle_invalid_data(self) -> bool:
        """Toggle invalid-data circle display flag and return new state."""
        return self.set_circle_invalid_data(not self._circle_invalid_data)

    def _emit_validation_mutation(self, target_sheet: str) -> None:
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.validation_changed.emit(canonical)
        self.cells_changed.emit(canonical)
        self._emit_undo_state()

    def _emit_outline_mutation(self, target_sheet: str) -> None:
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.outline_changed.emit(canonical)
        self.dimensions_changed.emit(canonical)
        self.cells_changed.emit(canonical)
        self.tables_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()

    def set_validation(
        self,
        sqref: str | tuple[int, int, int, int] | list[Any],
        rule: dict[str, Any],
        *,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Set an undoable Data Validation rule on `sqref` for `sheet`."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        created = self._wb.set_validation(target_sheet, sqref, rule)
        self._emit_validation_mutation(target_sheet)
        return created

    def delete_validation(
        self,
        r0: int | None = None,
        c0: int | None = None,
        r1: int | None = None,
        c1: int | None = None,
        *,
        sheet: str | None = None,
    ) -> None:
        """Delete Data Validation rules intersecting `(r0, c0)..(r1, c1)` or clear all."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.delete_validation(
            target_sheet,
            None if r0 is None else int(r0),
            None if c0 is None else int(c0),
            None if r1 is None else int(r1),
            None if c1 is None else int(c1),
        )
        self._emit_validation_mutation(target_sheet)

    def get_validation_at(
        self, row: int, col: int, sheet: str | None = None
    ) -> dict[str, Any] | None:
        """Return active Data Validation rule dict covering `(row, col)`, or None."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_validation_at(target_sheet, int(row), int(col))

    def list_validations(self, sheet: str | None = None) -> list[dict[str, Any]]:
        """List all Data Validation rules on `sheet`."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.list_validations(target_sheet)

    def get_validation_dropdown_items(
        self, row: int, col: int, sheet: str | None = None
    ) -> list[str]:
        """Return List dropdown items for `(row, col)` if present."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_validation_dropdown_items(target_sheet, int(row), int(col))

    def validate_cell_input(
        self, row: int, col: int, raw_input: str, sheet: str | None = None
    ) -> dict[str, Any]:
        """Validate `raw_input` against the active Data Validation rule at `(row, col)`."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.validate_cell_input(target_sheet, int(row), int(col), str(raw_input))

    def find_invalid_cells(self, sheet: str | None = None) -> list[tuple[int, int]]:
        """Return sorted list of `(row, col)` coordinates failing active Data Validation rules."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.find_invalid_cells(target_sheet)

    def remove_duplicates(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        col_offsets: list[int],
        *,
        has_header: bool = True,
        sheet: str | None = None,
    ) -> dict[str, int]:
        """Remove duplicate rows in `(r0, c0)..(r1, c1)` across `col_offsets` atomically."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        res = self._wb.remove_duplicates(
            target_sheet,
            int(r0),
            int(c0),
            int(r1),
            int(c1),
            [int(c) for c in col_offsets],
            bool(has_header),
        )
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.cells_changed.emit(canonical)
        self.style_changed.emit(canonical)
        self.tables_changed.emit(canonical)
        self.filters_changed.emit(canonical)
        self.dimensions_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()
        return res

    def flash_fill(
        self,
        r0: int | None = None,
        c0: int | None = None,
        r1: int | None = None,
        c1: int | None = None,
        *,
        sheet: str | None = None,
    ) -> list[dict[str, Any]]:
        """Apply Flash Fill pattern induction over selection or given bounds."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        if r0 is None or c0 is None or r1 is None or c1 is None:
            sel = self._selection_ranges[0] if self._selection_ranges else (*self._active_cell, *self._active_cell)
            r0, c0, r1, c1 = sel
        edits = self._wb.flash_fill(target_sheet, int(r0), int(c0), int(r1), int(c1))
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.range_committed.emit(canonical)
        self.cells_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()
        return edits

    def goal_seek(
        self,
        target_row: int,
        target_col: int,
        target_value: float,
        changing_row: int,
        changing_col: int,
        *,
        target_sheet: str | None = None,
        changing_sheet: str | None = None,
    ) -> dict[str, Any]:
        """Run Goal Seek driving `(target_row, target_col)` to `target_value` by varying changing cell."""
        t_sheet = target_sheet if target_sheet is not None else self._active_sheet
        c_sheet = changing_sheet if changing_sheet is not None else t_sheet
        res = self._wb.goal_seek(
            t_sheet,
            int(target_row),
            int(target_col),
            float(target_value),
            c_sheet,
            int(changing_row),
            int(changing_col),
        )
        canon_c = self._find_canonical_sheet(c_sheet) or c_sheet
        canon_t = self._find_canonical_sheet(t_sheet) or t_sheet
        self._record_undoable_mutation()
        self.cell_committed.emit(canon_c, int(changing_row), int(changing_col))
        self.cells_changed.emit(canon_c)
        if canon_t != canon_c:
            self.cells_changed.emit(canon_t)
        self._emit_charts_if_present(canon_c)
        self._emit_undo_state()
        return res

    def group_rows(self, r0: int, r1: int, *, sheet: str | None = None) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.group_rows(target_sheet, int(r0), int(r1))
        self._emit_outline_mutation(target_sheet)

    def ungroup_rows(self, r0: int, r1: int, *, sheet: str | None = None) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.ungroup_rows(target_sheet, int(r0), int(r1))
        self._emit_outline_mutation(target_sheet)

    def group_cols(self, c0: int, c1: int, *, sheet: str | None = None) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.group_cols(target_sheet, int(c0), int(c1))
        self._emit_outline_mutation(target_sheet)

    def ungroup_cols(self, c0: int, c1: int, *, sheet: str | None = None) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.ungroup_cols(target_sheet, int(c0), int(c1))
        self._emit_outline_mutation(target_sheet)

    def toggle_row_outline_group(
        self, summary_row: int, collapsed: bool, *, sheet: str | None = None
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.toggle_row_outline_group(target_sheet, int(summary_row), bool(collapsed))
        self._emit_outline_mutation(target_sheet)

    def toggle_col_outline_group(
        self, summary_col: int, collapsed: bool, *, sheet: str | None = None
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.toggle_col_outline_group(target_sheet, int(summary_col), bool(collapsed))
        self._emit_outline_mutation(target_sheet)

    def show_outline_level(
        self, axis: str, level: int, *, sheet: str | None = None
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.show_outline_level(target_sheet, str(axis), int(level))
        self._emit_outline_mutation(target_sheet)

    def get_outline_info(self, sheet: str | None = None) -> dict[str, Any]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_outline_info(target_sheet)

    def get_col_outline_info(self, sheet: str | None = None) -> dict[str, Any]:
        """Return column outline levels, collapsed summary columns, and summary direction."""
        info = self.get_outline_info(sheet)
        return {
            "col_levels": info.get("col_levels", []),
            "collapsed_cols": info.get("collapsed_cols", []),
            "max_col_level": info.get("max_col_level", 0),
            "summary_right": info.get("summary_right", True),
        }

    def set_col_outline(
        self,
        c0: int,
        c1: int,
        *,
        group: bool = True,
        sheet: str | None = None,
    ) -> None:
        """Group or ungroup column outline levels across ``c0..=c1``."""
        if group:
            self.group_cols(c0, c1, sheet=sheet)
        else:
            self.ungroup_cols(c0, c1, sheet=sheet)

    def insert_subtotal_groups(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        group_by_col_offset: int,
        calc: str,
        subtotal_col_offsets: list[int],
        *,
        replace_existing: bool = True,
        summary_below: bool = True,
        sheet: str | None = None,
    ) -> dict[str, int]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        res = self._wb.insert_subtotal_groups(
            target_sheet,
            int(r0),
            int(c0),
            int(r1),
            int(c1),
            int(group_by_col_offset),
            str(calc),
            [int(x) for x in subtotal_col_offsets],
            bool(replace_existing),
            bool(summary_below),
        )
        self._emit_outline_mutation(target_sheet)
        return res

    # ------------------------------------------------------------------
    # Phase 6 Task 1: Floating Drawings, Media & Cell Comments CRUD
    # ------------------------------------------------------------------

    def _emit_drawing_mutation(self, target_sheet: str) -> None:
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.drawings_changed.emit(canonical)
        self._emit_undo_state()

    def _emit_comment_mutation(self, target_sheet: str) -> None:
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.comments_changed.emit(canonical)
        self.cells_changed.emit(canonical)
        self._emit_undo_state()

    def add_shape(
        self,
        preset: str = "rect",
        text: str = "",
        x: float = 0.0,
        y: float = 0.0,
        width: float = 120.0,
        height: float = 60.0,
        *,
        placement: str | int | None = None,
        name: str | None = None,
        style: dict[str, Any] | None = None,
        rotation_deg: float = 0.0,
        hidden: bool = False,
        locked: bool = False,
        anchor: dict[str, Any] | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Add an undoable floating shape or text box to ``sheet``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        created = self._wb.add_shape(
            target_sheet,
            preset=str(preset),
            text=str(text),
            x=float(x),
            y=float(y),
            width=float(width),
            height=float(height),
            placement=placement,
            name=name,
            style=style,
            rotation_deg=float(rotation_deg),
            hidden=bool(hidden),
            locked=bool(locked),
            anchor=anchor,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        self._emit_drawing_mutation(target_sheet)
        return created

    def add_picture(
        self,
        image_bytes: bytes,
        *,
        extension: str | None = None,
        content_type: str | None = None,
        x: float = 0.0,
        y: float = 0.0,
        width: float = 120.0,
        height: float = 120.0,
        placement: str | int | None = None,
        name: str | None = None,
        description: str = "",
        rotation_deg: float = 0.0,
        hidden: bool = False,
        locked: bool = False,
        anchor: dict[str, Any] | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
        camera_range: str | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Add an undoable floating picture (deduplicated into Workbook media) to ``sheet``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        created = self._wb.add_picture(
            target_sheet,
            bytes(image_bytes),
            extension=extension,
            content_type=content_type,
            x=float(x),
            y=float(y),
            width=float(width),
            height=float(height),
            placement=placement,
            name=name,
            description=str(description),
            rotation_deg=float(rotation_deg),
            hidden=bool(hidden),
            locked=bool(locked),
            anchor=anchor,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
            camera_range=camera_range,
        )
        self._emit_drawing_mutation(target_sheet)
        return created

    def add_camera_picture(
        self,
        cell_range: str,
        *,
        image_bytes: bytes | None = None,
        x: float = 0.0,
        y: float = 0.0,
        width: float = 180.0,
        height: float = 90.0,
        placement: str | int | None = "move",
        name: str | None = None,
        description: str = "",
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Add a live Camera linked picture pointing to ``cell_range``."""
        raw_img = bytes(image_bytes) if image_bytes else _CAMERA_PLACEHOLDER_PNG
        return self.add_picture(
            raw_img,
            extension="png",
            content_type="image/png",
            x=x,
            y=y,
            width=width,
            height=height,
            placement=placement,
            name=name,
            description=description,
            default_col_px=default_col_px,
            default_row_px=default_row_px,
            camera_range=str(cell_range),
            sheet=sheet,
        )

    def list_drawings(
        self,
        sheet: str | None = None,
        *,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> list[dict[str, Any]]:
        """List all floating drawings on ``sheet`` in Z-order."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.list_drawings(
            target_sheet,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )

    def get_drawing_rects(
        self,
        sheet: str | None = None,
        *,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> list[dict[str, Any]]:
        """Return resolved pixel rects ``(x, y, width, height)`` for drawings on ``sheet``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_drawing_rects(
            target_sheet,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )

    def update_drawing(
        self,
        drawing_id: int,
        *,
        x: float | None = None,
        y: float | None = None,
        width: float | None = None,
        height: float | None = None,
        placement: str | int | None = None,
        anchor: dict[str, Any] | None = None,
        name: str | None = None,
        rotation_deg: float | None = None,
        hidden: bool | None = None,
        locked: bool | None = None,
        text: str | None = None,
        preset: str | None = None,
        style: dict[str, Any] | None = None,
        description: str | None = None,
        camera_range: str | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
        sheet: str | None = None,
        source_xml: str | None = None,
    ) -> dict[str, Any]:
        """Update a drawing's position, size, rotation, style, text, camera range, or metadata."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        if source_xml is None and (text is not None or preset is not None or style):
            kept = next((d for d in self.list_drawings(target_sheet) if int(d["id"]) == int(drawing_id)), {})
            if kept.get("source") and kept.get("kind") == "shape":
                from hms_excel.ui.dml_edit import follow_fields

                source_xml = follow_fields(str(kept["source"]), text=text, preset=preset, style=style)
        updated = self._wb.update_drawing(
            target_sheet,
            int(drawing_id),
            x=None if x is None else float(x),
            y=None if y is None else float(y),
            width=None if width is None else float(width),
            height=None if height is None else float(height),
            placement=placement,
            anchor=anchor,
            name=name,
            rotation_deg=None if rotation_deg is None else float(rotation_deg),
            hidden=hidden,
            locked=locked,
            text=text,
            preset=preset,
            style=style,
            description=description,
            camera_range=camera_range,
            source_xml=source_xml,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._emit_drawing_mutation(canonical)
        if updated.get("kind") == "chart" or updated.get("chart_id") is not None:
            self.charts_changed.emit(canonical)
        return updated

    def update_camera_picture_range(
        self, drawing_id: int, cell_range: str, *, sheet: str | None = None
    ) -> dict[str, Any]:
        """Retarget a Camera linked picture drawing's linked range."""
        return self.update_drawing(
            drawing_id,
            camera_range=str(cell_range),
            sheet=sheet,
        )

    def insert_shape(
        self, preset: str, *, text: str = "", x: float, y: float, width: float, height: float, name: str | None = None, sheet: str | None = None
    ) -> dict[str, Any]:
        """Put in a shape or line of the gallery with the look Excel gives a new one."""
        from hms_excel.ui.dml_edit import new_shape

        known, text, style, xml = new_shape(preset, text)
        with self.undo_group("Insert Shape"):
            made = self.add_shape(preset=known, text=text, x=x, y=y, width=width, height=height, name=name, style=style, sheet=sheet)
            return self.update_drawing(int(made["id"]), source_xml=xml, sheet=sheet)

    def copy_drawing(
        self, drawing_id: int, *, to_sheet: str | None = None, dx: float = 0.0, dy: float = 0.0, sheet: str | None = None
    ) -> dict[str, Any]:
        """Copy a shape or picture with its whole look, moved by ``dx``, ``dy`` pixels."""
        source = sheet if sheet is not None else self._active_sheet
        target = to_sheet if to_sheet is not None else source
        created = self._wb.copy_drawing(source, int(drawing_id), to_sheet=target, dx=float(dx), dy=float(dy))
        self._emit_drawing_mutation(self._find_canonical_sheet(target) or target)
        return created

    def reorder_drawing(
        self,
        drawing_id: int,
        action: str,
        *,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
        sheet: str | None = None,
    ) -> list[dict[str, Any]]:
        """Reorder drawing Z-order (``bring_to_front``, ``send_to_back``, ``bring_forward``, ``send_backward``)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        reordered = self._wb.reorder_drawing(
            target_sheet,
            int(drawing_id),
            str(action),
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        self._emit_drawing_mutation(target_sheet)
        return reordered

    def add_form_control(
        self,
        control_kind: str = "button",
        label: str = "",
        x: float = 0.0,
        y: float = 0.0,
        width: float = 110.0,
        height: float = 28.0,
        *,
        macro_name: str | None = None,
        linked_cell: str | None = None,
        input_range: str | None = None,
        checked: bool = False,
        value: int = 0,
        min_val: int = 0,
        max_val: int = 100,
        step: int = 1,
        name: str | None = None,
        anchor: dict[str, Any] | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Insert an interactive Sheet Form Control (`button`, `checkbox`, `option_button`, `spin_button`, `list_box`, `combo_box`)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        created = self._wb.add_form_control(
            target_sheet,
            str(control_kind),
            label=str(label),
            x=float(x),
            y=float(y),
            width=float(width),
            height=float(height),
            macro_name=macro_name,
            linked_cell=linked_cell,
            checked=bool(checked),
            value=int(value),
            min=int(min_val),
            max=int(max_val),
            step=int(step),
            name=name,
            anchor=anchor,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
            input_range=input_range,
        )
        self._emit_drawing_mutation(target_sheet)
        return created

    def update_form_control(
        self,
        drawing_id: int,
        *,
        label: str | None = None,
        macro_name: str | None = None,
        linked_cell: str | None = None,
        input_range: str | None = None,
        checked: bool | None = None,
        value: int | None = None,
        min_val: int | None = None,
        max_val: int | None = None,
        step: int | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Update properties (label, assigned macro, linked cell, input range, bounds/value) of a Form Control."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        updated = self._wb.update_form_control(
            target_sheet,
            int(drawing_id),
            label=label,
            macro_name=macro_name,
            linked_cell=linked_cell,
            checked=checked,
            value=value,
            min=min_val,
            max=max_val,
            step=step,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
            input_range=input_range,
        )
        self._emit_drawing_mutation(target_sheet)
        return updated

    def activate_form_control(
        self,
        drawing_id: int,
        *,
        delta: int = 1,
        selected_index: int | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Activate a Form Control (toggle/step/select item), updating linked cell + charts."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        updated = self._wb.activate_form_control(
            target_sheet,
            int(drawing_id),
            delta=int(delta),
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
            selected_index=selected_index,
        )
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.drawings_changed.emit(canonical)
        for sh in self._wb.sheet_names():
            self.range_committed.emit(sh)
            self.cells_changed.emit(sh)
            self._emit_charts_if_present(sh)
        self._emit_undo_state()
        return updated

    def click_form_control(
        self,
        drawing_id: int,
        *,
        delta: int = 1,
        selected_index: int | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Handle interactive click on a Form Control: update state/linked cell and run assigned VBA macro."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        drw = next(
            (
                d
                for d in self.list_drawings(
                    target_sheet,
                    default_col_px=default_col_px,
                    default_row_px=default_row_px,
                )
                if int(d["id"]) == int(drawing_id)
            ),
            None,
        )
        if drw is None:
            raise ValueError(f"Form control {drawing_id} not found")
        ctrl_kind = str(drw.get("control_kind") or "button")
        macro_name = str(drw.get("macro_name") or "").strip()
        macro_result: dict[str, Any] | None = None
        if ctrl_kind != "button" and macro_name:
            with self.undo_group("Form Control"):
                drw = self.activate_form_control(
                    drawing_id,
                    delta=delta,
                    selected_index=selected_index,
                    default_col_px=default_col_px,
                    default_row_px=default_row_px,
                    sheet=target_sheet,
                )
                macro_result = self.run_vba_macro(macro_name, sheet=target_sheet)
        else:
            if ctrl_kind != "button":
                drw = self.activate_form_control(
                    drawing_id,
                    delta=delta,
                    selected_index=selected_index,
                    default_col_px=default_col_px,
                    default_row_px=default_row_px,
                    sheet=target_sheet,
                )
            if macro_name:
                macro_result = self.run_vba_macro(macro_name, sheet=target_sheet)
        return {"control": drw, "macro_result": macro_result}

    def resolve_form_control_items(
        self,
        drw: dict[str, Any],
        *,
        sheet: str | None = None,
    ) -> list[str]:
        """Evaluate ``input_range`` of a ``list_box``/``combo_box`` into formatted item labels."""
        raw = str(drw.get("input_range") or "").strip().lstrip("=").strip()
        if not raw:
            return []
        default_sheet = sheet if sheet is not None else self._active_sheet
        if "!" in raw:
            sh_part, rng_part = raw.rsplit("!", 1)
            target_sheet = sh_part.strip().strip("'").replace("''", "'") or default_sheet
        else:
            target_sheet = default_sheet
            rng_part = raw
        if target_sheet.lower() not in {s.lower() for s in self.sheet_names()}:
            return []
        try:
            (r0, c0), (r1, c1) = parse_a1_or_range(rng_part)
        except ValueError:
            return []
        items: list[str] = []
        try:
            if r0 == r1:
                for c in range(c0, min(c1 + 1, c0 + 500)):
                    disp = self.get_cell_display(r0, c, sheet=target_sheet)
                    items.append(disp if disp else "")
            else:
                for r in range(r0, min(r1 + 1, r0 + 500)):
                    disp = self.get_cell_display(r, c0, sheet=target_sheet)
                    items.append(disp if disp else "")
        except (ValueError, RuntimeError):
            return []
        return items

    def delete_drawing(self, drawing_id: int, sheet: str | None = None) -> None:
        """Delete a floating drawing by ``drawing_id``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        before_charts = len(self._wb.list_charts(canonical))
        self._wb.delete_drawing(target_sheet, int(drawing_id))
        after_charts = len(self._wb.list_charts(canonical))
        self._emit_drawing_mutation(canonical)
        if after_charts != before_charts:
            self.charts_changed.emit(canonical)

    def get_media_bytes(self, media_id: int) -> bytes | None:
        """Return stored binary bytes for ``media_id``, or ``None`` if absent."""
        return self._wb.get_media_bytes(int(media_id))

    def get_media_info(self, media_id: int) -> dict[str, Any] | None:
        """Return media metadata dict for ``media_id``, or ``None`` if absent."""
        return self._wb.get_media_info(int(media_id))

    def get_cell_comment(
        self, row: int, col: int, sheet: str | None = None
    ) -> str | None:
        """Return cell comment text at ``(row, col)``, or ``None``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_cell_comment(target_sheet, int(row), int(col))

    def set_comment(
        self,
        row: int,
        col: int,
        text: str,
        *,
        author: str | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Add or update an undoable cell comment/note at ``(row, col)``."""
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        cmt = self._wb.set_comment(
            target_sheet, int(row), int(col), str(text), author=author
        )
        self._emit_comment_mutation(target_sheet)
        return cmt

    def delete_comment(
        self, row: int, col: int, *, sheet: str | None = None
    ) -> None:
        """Delete an undoable cell comment/note at ``(row, col)``."""
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.delete_comment(target_sheet, int(row), int(col))
        self._emit_comment_mutation(target_sheet)

    def list_comments(self, sheet: str | None = None) -> list[dict[str, Any]]:
        """List all cell comments on ``sheet`` sorted by ``(row, col)``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.list_comments(target_sheet)

    # ------------------------------------------------------------------
    # Phase 6 Task 2: Interactive Chart Engine
    # ------------------------------------------------------------------

    def _emit_sparklines_if_present(self, default_sheet: str | None = None) -> None:
        sheets = self._sparkline_sheet_names()
        if not sheets:
            return
        for sh in sorted(sheets):
            self.sparklines_changed.emit(sh or default_sheet or self._active_sheet)

    def _emit_charts_if_present(self, default_sheet: str | None = None) -> None:
        charts = self._wb.list_charts(None)
        if charts:
            seen: set[str] = set()
            for ch in charts:
                sh = ch.get("sheet") or default_sheet or self._active_sheet
                if sh not in seen:
                    seen.add(sh)
                    self.charts_changed.emit(sh)
        self._emit_sparklines_if_present(default_sheet)

    def _emit_chart_mutation(self, target_sheet: str) -> None:
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.charts_changed.emit(canonical)
        self.drawings_changed.emit(canonical)
        self._emit_undo_state()

    def create_chart(
        self,
        chart_type: str | int = "column_clustered",
        *,
        series: list[dict[str, Any]] | None = None,
        x: float = 48.0,
        y: float = 48.0,
        width: float = 480.0,
        height: float = 300.0,
        placement: str | int | None = None,
        anchor: dict[str, Any] | None = None,
        drawing_name: str | None = None,
        hidden: bool = False,
        locked: bool = False,
        rotation_deg: float = 0.0,
        title: str | None = None,
        title_formula: str | None = None,
        show_legend: bool = True,
        legend_pos: str | int | None = None,
        plot_visible_only: bool = True,
        display_blanks_as: str | int | None = None,
        row_col: str | int | None = None,
        source_range: str | None = None,
        pivot_source: dict[str, Any] | None = None,
        style_id: int | None = None,
        hole_size_pct: int = 50,
        gap_width_pct: int | None = None,
        overlap_pct: int | None = None,
        vary_colors: bool | None = None,
        of_pie_split_type: str | None = None,
        of_pie_split_pos: float | None = None,
        of_pie_second_size_pct: int | None = None,
        of_pie_custom_split_pts: list[int] | None = None,
        x_axis: dict[str, Any] | None = None,
        y_axis: dict[str, Any] | None = None,
        secondary_x_axis: dict[str, Any] | None = None,
        secondary_y_axis: dict[str, Any] | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Create an undoable interactive chart linked to a floating drawing frame."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        created = self._wb.create_chart(
            target_sheet,
            chart_type=chart_type,
            series=series,
            x=float(x),
            y=float(y),
            width=float(width),
            height=float(height),
            placement=placement,
            anchor=anchor,
            drawing_name=drawing_name,
            hidden=bool(hidden),
            locked=bool(locked),
            rotation_deg=float(rotation_deg),
            title=title,
            title_formula=title_formula,
            show_legend=bool(show_legend),
            legend_pos=legend_pos,
            plot_visible_only=bool(plot_visible_only),
            display_blanks_as=display_blanks_as,
            row_col=row_col,
            source_range=source_range,
            pivot_source=pivot_source,
            style_id=style_id,
            hole_size_pct=int(hole_size_pct),
            gap_width_pct=gap_width_pct,
            overlap_pct=overlap_pct,
            vary_colors=vary_colors,
            of_pie_split_type=of_pie_split_type,
            of_pie_split_pos=None if of_pie_split_pos is None else float(of_pie_split_pos),
            of_pie_second_size_pct=(
                None if of_pie_second_size_pct is None else int(of_pie_second_size_pct)
            ),
            of_pie_custom_split_pts=of_pie_custom_split_pts,
            x_axis=x_axis,
            y_axis=y_axis,
            secondary_x_axis=secondary_x_axis,
            secondary_y_axis=secondary_y_axis,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        self._emit_chart_mutation(target_sheet)
        return created

    def create_chart_from_selection(
        self,
        r0: int | None = None,
        c0: int | None = None,
        r1: int | None = None,
        c1: int | None = None,
        *,
        chart_type: str | int = "column_clustered",
        row_col: str | int | None = None,
        title: str | None = None,
        has_headers: bool | None = None,
        x: float | None = None,
        y: float | None = None,
        width: float = 480.0,
        height: float = 300.0,
        placement: str | int | None = None,
        anchor: dict[str, Any] | None = None,
        drawing_name: str | None = None,
        hidden: bool = False,
        locked: bool = False,
        rotation_deg: float = 0.0,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Infer headers and plot orientation from selection bounds and create an undoable chart."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        if r0 is None or c0 is None or r1 is None or c1 is None:
            r0, c0, r1, c1 = self.effective_data_range()
        created = self._wb.create_chart_from_selection(
            target_sheet,
            int(r0),
            int(c0),
            int(r1),
            int(c1),
            chart_type=chart_type,
            row_col=row_col,
            title=title,
            has_headers=has_headers,
            x=None if x is None else float(x),
            y=None if y is None else float(y),
            width=float(width),
            height=float(height),
            placement=placement,
            anchor=anchor,
            drawing_name=drawing_name,
            hidden=bool(hidden),
            locked=bool(locked),
            rotation_deg=float(rotation_deg),
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        self._emit_chart_mutation(target_sheet)
        return created

    def get_chart(
        self,
        chart_id: int,
        *,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Return chart specification dict for ``chart_id``."""
        return self._wb.get_chart(
            int(chart_id),
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )

    def list_charts(
        self,
        sheet: str | None = None,
        *,
        all_sheets: bool = False,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> list[dict[str, Any]]:
        """List charts on ``sheet`` (defaults to active sheet unless ``all_sheets=True``)."""
        target = None if all_sheets else (sheet if sheet is not None else self._active_sheet)
        return self._wb.list_charts(
            target,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )

    def update_chart(
        self,
        chart_id: int,
        *,
        chart_type: str | int | None = None,
        title: str | None = None,
        clear_title: bool = False,
        title_formula: str | None = None,
        clear_title_formula: bool = False,
        show_legend: bool | None = None,
        legend_pos: str | int | None = None,
        plot_visible_only: bool | None = None,
        display_blanks_as: str | int | None = None,
        row_col: str | int | None = None,
        source_range: str | None = None,
        clear_source_range: bool = False,
        pivot_source: dict[str, Any] | None = None,
        clear_pivot_source: bool = False,
        style_id: int | None = None,
        clear_style_id: bool = False,
        hole_size_pct: int | None = None,
        gap_width_pct: int | None = None,
        overlap_pct: int | None = None,
        vary_colors: bool | None = None,
        of_pie_custom_split_pts: list[int] | None = None,
        series: list[dict[str, Any]] | None = None,
        x_axis: dict[str, Any] | None = None,
        y_axis: dict[str, Any] | None = None,
        secondary_x_axis: dict[str, Any] | None = None,
        clear_secondary_x_axis: bool = False,
        secondary_y_axis: dict[str, Any] | None = None,
        clear_secondary_y_axis: bool = False,
        x: float | None = None,
        y: float | None = None,
        width: float | None = None,
        height: float | None = None,
        placement: str | int | None = None,
        anchor: dict[str, Any] | None = None,
        drawing_name: str | None = None,
        hidden: bool | None = None,
        locked: bool | None = None,
        rotation_deg: float | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Update chart spec, axes, trendlines, or linked frame geometry with undo/redo."""
        updated = self._wb.update_chart(
            int(chart_id),
            chart_type=chart_type,
            title=title,
            clear_title=bool(clear_title),
            title_formula=title_formula,
            clear_title_formula=bool(clear_title_formula),
            show_legend=show_legend,
            legend_pos=legend_pos,
            plot_visible_only=plot_visible_only,
            display_blanks_as=display_blanks_as,
            row_col=row_col,
            source_range=source_range,
            clear_source_range=bool(clear_source_range),
            pivot_source=pivot_source,
            clear_pivot_source=bool(clear_pivot_source),
            style_id=style_id,
            clear_style_id=bool(clear_style_id),
            hole_size_pct=hole_size_pct,
            gap_width_pct=gap_width_pct,
            overlap_pct=overlap_pct,
            vary_colors=vary_colors,
            of_pie_custom_split_pts=of_pie_custom_split_pts,
            series=series,
            x_axis=x_axis,
            y_axis=y_axis,
            secondary_x_axis=secondary_x_axis,
            clear_secondary_x_axis=bool(clear_secondary_x_axis),
            secondary_y_axis=secondary_y_axis,
            clear_secondary_y_axis=bool(clear_secondary_y_axis),
            x=None if x is None else float(x),
            y=None if y is None else float(y),
            width=None if width is None else float(width),
            height=None if height is None else float(height),
            placement=placement,
            anchor=anchor,
            drawing_name=drawing_name,
            hidden=hidden,
            locked=locked,
            rotation_deg=None if rotation_deg is None else float(rotation_deg),
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        self._emit_chart_mutation(updated.get("sheet", self._active_sheet))
        return updated

    def delete_chart(self, chart_id: int) -> None:
        """Delete chart ``chart_id`` and its linked drawing frame with undo/redo."""
        info = self._wb.get_chart(int(chart_id))
        target_sheet = info.get("sheet", self._active_sheet)
        self._wb.delete_chart(int(chart_id))
        self._emit_chart_mutation(target_sheet)

    def evaluate_chart_snapshot(
        self,
        chart_id: int,
        *,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Evaluate live cell formulas, visibility filters, trendlines, and axes for ``chart_id``."""
        return self._wb.evaluate_chart_snapshot(
            int(chart_id),
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )

    def preview_chart_from_selection(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        *,
        sheet: str | None = None,
        chart_type: str | int | None = None,
        row_col: str | int | None = None,
        title: str | None = None,
        has_headers: bool | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Infer a ChartSpec preview dict from a cell rectangle without mutating workbook state."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.preview_chart_from_selection(
            target_sheet,
            int(r0),
            int(c0),
            int(r1),
            int(c1),
            chart_type=chart_type,
            row_col=row_col,
            title=title,
            has_headers=has_headers,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )

    def preview_chart_snapshot(
        self,
        *,
        sheet: str | None = None,
        chart_id: int | None = None,
        chart_type: str | int | None = None,
        title: str | None = None,
        clear_title: bool = False,
        title_formula: str | None = None,
        clear_title_formula: bool = False,
        show_legend: bool | None = None,
        legend_pos: str | int | None = None,
        plot_visible_only: bool | None = None,
        display_blanks_as: str | int | None = None,
        row_col: str | int | None = None,
        source_range: str | None = None,
        clear_source_range: bool = False,
        pivot_source: dict[str, Any] | None = None,
        clear_pivot_source: bool = False,
        style_id: int | None = None,
        clear_style_id: bool = False,
        hole_size_pct: int | None = None,
        gap_width_pct: int | None = None,
        overlap_pct: int | None = None,
        vary_colors: bool | None = None,
        of_pie_custom_split_pts: list[int] | None = None,
        series: list[dict[str, Any]] | None = None,
        x_axis: dict[str, Any] | None = None,
        y_axis: dict[str, Any] | None = None,
        secondary_x_axis: dict[str, Any] | None = None,
        clear_secondary_x_axis: bool = False,
        secondary_y_axis: dict[str, Any] | None = None,
        clear_secondary_y_axis: bool = False,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Evaluate an un-committed ChartSpec preview snapshot via Rust without mutating undo history."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.preview_chart_snapshot(
            target_sheet,
            chart_id=None if chart_id is None else int(chart_id),
            chart_type=chart_type,
            title=title,
            clear_title=bool(clear_title),
            title_formula=title_formula,
            clear_title_formula=bool(clear_title_formula),
            show_legend=show_legend,
            legend_pos=legend_pos,
            plot_visible_only=plot_visible_only,
            display_blanks_as=display_blanks_as,
            row_col=row_col,
            source_range=source_range,
            clear_source_range=bool(clear_source_range),
            pivot_source=pivot_source,
            clear_pivot_source=bool(clear_pivot_source),
            style_id=style_id,
            clear_style_id=bool(clear_style_id),
            hole_size_pct=hole_size_pct,
            gap_width_pct=gap_width_pct,
            overlap_pct=overlap_pct,
            vary_colors=vary_colors,
            of_pie_custom_split_pts=of_pie_custom_split_pts,
            series=series,
            x_axis=x_axis,
            y_axis=y_axis,
            secondary_x_axis=secondary_x_axis,
            clear_secondary_x_axis=bool(clear_secondary_x_axis),
            secondary_y_axis=secondary_y_axis,
            clear_secondary_y_axis=bool(clear_secondary_y_axis),
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )

    # ------------------------------------------------------------------
    # Phase 6 Task 3: PivotTable, PivotCache, Grouping & Slicers
    # ------------------------------------------------------------------

    def _emit_pivots_if_present(self, default_sheet: str | None = None) -> None:
        sheets = self._pivot_sheet_names()
        if not sheets:
            return
        for sh in sorted(sheets):
            self.pivots_changed.emit(sh or default_sheet or self._active_sheet)

    def _emit_pivot_mutation(
        self, affected_sheets: set[str], *, emit_cells: bool = True
    ) -> None:
        self._record_undoable_mutation()
        for sh in sorted(affected_sheets):
            canon = self._find_canonical_sheet(sh) or sh
            self.pivots_changed.emit(canon)
            if emit_cells:
                self.style_changed.emit(canon)
                self.range_committed.emit(canon)
                self.cells_changed.emit(canon)
        if emit_cells:
            self._emit_charts_if_present(self._active_sheet)
            emitted = {self._active_sheet}
            for ch in self._wb.list_charts(None):
                if ch.get("pivot_source") is not None:
                    csh = self._find_canonical_sheet(ch.get("sheet", "")) or ch.get("sheet", "")
                    if csh and csh not in emitted:
                        emitted.add(csh)
                        self.charts_changed.emit(csh)
        self._emit_undo_state()

    def create_pivot_table(
        self,
        *,
        dest_sheet: str | None = None,
        top_left: tuple[int, int] | str = (0, 0),
        source_sheet: str | None = None,
        source_range: tuple[int, int, int, int] | str | None = None,
        source_table: str | None = None,
        source_model_table: str | None = None,
        cache_id: int | None = None,
        name: str | None = None,
        fields: list[dict[str, Any]] | None = None,
        data_fields: list[dict[str, Any]] | None = None,
        calculated_fields: list[dict[str, Any]] | None = None,
        calculated_items: list[dict[str, Any]] | None = None,
        style: dict[str, Any] | str | None = None,
        row_grand_totals: bool = True,
        col_grand_totals: bool = True,
        compact_layout: bool = False,
        report_layout: str | int | None = None,
        repeat_all_labels: bool = True,
        insert_blank_rows: bool = False,
        values_in_rows: bool = False,
    ) -> dict[str, Any]:
        """Create a PivotTable from a range, ExcelTable, Data Model table, or existing PivotCache."""
        target_dest = dest_sheet if dest_sheet is not None else self._active_sheet
        eff_source_sheet = source_sheet
        if eff_source_sheet is None and (
            isinstance(source_range, tuple)
            or (isinstance(source_range, str) and "!" not in source_range)
        ):
            eff_source_sheet = self._active_sheet
        pt = self._wb.create_pivot_table(
            target_dest,
            top_left,
            source_sheet=eff_source_sheet,
            source_range=source_range,
            source_table=source_table,
            cache_id=None if cache_id is None else int(cache_id),
            name=name,
            fields=fields,
            data_fields=data_fields,
            calculated_fields=calculated_fields,
            calculated_items=calculated_items,
            style=style,
            row_grand_totals=bool(row_grand_totals),
            col_grand_totals=bool(col_grand_totals),
            compact_layout=bool(compact_layout),
            report_layout=report_layout,
            repeat_all_labels=bool(repeat_all_labels),
            insert_blank_rows=bool(insert_blank_rows),
            values_in_rows=bool(values_in_rows),
            source_model_table=source_model_table,
        )
        self._emit_pivot_mutation({pt.get("sheet", target_dest)}, emit_cells=True)
        return pt

    def get_pivot_table(self, pivot_id: int) -> dict[str, Any]:
        """Return full metadata for PivotTable ``pivot_id``."""
        return self._wb.get_pivot_table(int(pivot_id))

    def list_pivot_tables(
        self, sheet: str | None = None, *, all_sheets: bool = False
    ) -> list[dict[str, Any]]:
        """List PivotTables on ``sheet`` (active sheet by default, or all sheets)."""
        if all_sheets:
            return self._wb.list_pivot_tables(None)
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.list_pivot_tables(target_sheet)

    def get_pivot_cache(self, cache_id: int) -> dict[str, Any]:
        """Return metadata and cached fields for PivotCache ``cache_id``."""
        return self._wb.get_pivot_cache(int(cache_id))

    def list_pivot_caches(self) -> list[dict[str, Any]]:
        """List all PivotCaches in the workbook."""
        return self._wb.list_pivot_caches()

    def update_pivot_table(
        self,
        pivot_id: int,
        *,
        name: str | None = None,
        top_left: tuple[int, int] | str | None = None,
        fields: list[dict[str, Any]] | None = None,
        data_fields: list[dict[str, Any]] | None = None,
        calculated_fields: list[dict[str, Any]] | None = None,
        calculated_items: list[dict[str, Any]] | None = None,
        row_grand_totals: bool | None = None,
        col_grand_totals: bool | None = None,
        style: dict[str, Any] | str | None = None,
        compact_layout: bool | None = None,
        report_layout: str | int | None = None,
        repeat_all_labels: bool | None = None,
        insert_blank_rows: bool | None = None,
        values_in_rows: bool | None = None,
        refresh_cache: bool = False,
    ) -> dict[str, Any]:
        """Patch a PivotTable's fields, calculations, layout, destination, or style."""
        prev = self._wb.get_pivot_table(int(pivot_id))
        updated = self._wb.update_pivot_table(
            int(pivot_id),
            name=name,
            top_left=top_left,
            fields=fields,
            data_fields=data_fields,
            calculated_fields=calculated_fields,
            calculated_items=calculated_items,
            row_grand_totals=row_grand_totals,
            col_grand_totals=col_grand_totals,
            style=style,
            compact_layout=compact_layout,
            report_layout=report_layout,
            repeat_all_labels=repeat_all_labels,
            insert_blank_rows=insert_blank_rows,
            values_in_rows=values_in_rows,
            refresh_cache=bool(refresh_cache),
        )
        sheets = {prev.get("sheet", self._active_sheet), updated.get("sheet", self._active_sheet)}
        self._emit_pivot_mutation(sheets, emit_cells=True)
        return updated

    def refresh_pivot_table(self, pivot_id: int) -> dict[str, Any]:
        """Refresh a single PivotTable's cache and materialized sheet cells."""
        updated = self._wb.refresh_pivot_table(int(pivot_id))
        self._emit_pivot_mutation({updated.get("sheet", self._active_sheet)}, emit_cells=True)
        return updated

    def refresh_pivot_cache(self, cache_id: int) -> dict[str, Any]:
        """Refresh a PivotCache and all linked PivotTables."""
        cid = int(cache_id)
        sheets = {
            pt["sheet"]
            for pt in self._wb.list_pivot_tables(None)
            if pt.get("cache_id") == cid and pt.get("sheet")
        }
        cache = self._wb.refresh_pivot_cache(cid)
        if not sheets:
            sheets = {self._active_sheet}
        self._emit_pivot_mutation(sheets, emit_cells=True)
        return cache

    def delete_pivot_table(self, pivot_id: int) -> None:
        """Delete PivotTable ``pivot_id`` and clear its materialized range."""
        info = self._wb.get_pivot_table(int(pivot_id))
        sheets = {info.get("sheet", self._active_sheet)}
        self._wb.delete_pivot_table(int(pivot_id))
        self._emit_pivot_mutation(sheets, emit_cells=True)

    def create_pivot_slicer(
        self,
        *,
        field_name: str,
        sheet: str | None = None,
        pivot_id: int | None = None,
        cache_id: int | None = None,
        name: str | None = None,
        caption: str | None = None,
        target_pivot_ids: list[int] | None = None,
        cross_filter: str | int | None = None,
        sort_order: str | int | None = None,
        style_name: str | None = None,
        column_count: int = 1,
        row_height_emu: int = 228_600,
        x: float = 400.0,
        y: float = 20.0,
        width: float = 180.0,
        height: float = 220.0,
        placement: str | int | None = None,
        anchor: dict[str, Any] | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Create a PivotSlicer bound to a PivotCache field."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        slicer = self._wb.create_pivot_slicer(
            field_name,
            target_sheet,
            pivot_id=None if pivot_id is None else int(pivot_id),
            cache_id=None if cache_id is None else int(cache_id),
            name=name,
            caption=caption,
            target_pivot_ids=target_pivot_ids,
            cross_filter=cross_filter,
            sort_order=sort_order,
            style_name=style_name,
            column_count=int(column_count),
            row_height_emu=int(row_height_emu),
            x=float(x),
            y=float(y),
            width=float(width),
            height=float(height),
            placement=placement,
            anchor=anchor,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        self._emit_pivot_mutation({slicer.get("sheet", target_sheet)}, emit_cells=False)
        return slicer

    def get_pivot_slicer(
        self,
        slicer_id: int,
        *,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Return metadata and item states for slicer ``slicer_id``."""
        return self._wb.get_pivot_slicer(
            int(slicer_id),
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )

    def list_pivot_slicers(
        self,
        sheet: str | None = None,
        *,
        all_sheets: bool = False,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> list[dict[str, Any]]:
        """List PivotSlicers on ``sheet`` (active sheet by default, or all sheets)."""
        target = None if all_sheets else (sheet if sheet is not None else self._active_sheet)
        return self._wb.list_pivot_slicers(
            target,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )

    def get_slicer_items(self, slicer_id: int) -> list[dict[str, Any]]:
        """Return ordered item states (`value`, `selected`, `has_data`) for ``slicer_id``."""
        return self._wb.get_slicer_items(int(slicer_id))

    def _pivot_control_affected_sheets(self, ctrl_info: dict[str, Any]) -> set[str]:
        sheets: set[str] = set()
        if ctrl_info.get("sheet"):
            sheets.add(str(ctrl_info["sheet"]))
        cid = ctrl_info.get("cache_id")
        tids = set(ctrl_info.get("target_pivot_ids") or [])
        for pt in self._wb.list_pivot_tables(None):
            if pt.get("cache_id") == cid and (not tids or pt.get("id") in tids):
                if pt.get("sheet"):
                    sheets.add(str(pt["sheet"]))
        return sheets or {self._active_sheet}

    def _slicer_affected_sheets(self, slicer_info: dict[str, Any]) -> set[str]:
        return self._pivot_control_affected_sheets(slicer_info)

    def toggle_slicer_selection(
        self,
        slicer_id: int,
        item: str,
        *,
        multi_select: bool = False,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Toggle an item in PivotSlicer ``slicer_id`` and cascade linked PivotTables."""
        sl = self._wb.toggle_slicer_selection(
            int(slicer_id),
            str(item),
            multi_select=bool(multi_select),
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        self._emit_pivot_mutation(self._slicer_affected_sheets(sl), emit_cells=True)
        return sl

    def set_slicer_selection(
        self,
        slicer_id: int,
        selected_items: list[str] | None,
        *,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Set explicit selected items (or ``None`` for all) on PivotSlicer ``slicer_id``."""
        sl = self._wb.set_slicer_selection(
            int(slicer_id),
            selected_items,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        self._emit_pivot_mutation(self._slicer_affected_sheets(sl), emit_cells=True)
        return sl

    def clear_slicer_filter(
        self,
        slicer_id: int,
        *,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Reset PivotSlicer ``slicer_id`` to show all items and cascade linked PivotTables."""
        sl = self._wb.clear_slicer_filter(
            int(slicer_id),
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        self._emit_pivot_mutation(self._slicer_affected_sheets(sl), emit_cells=True)
        return sl

    def delete_pivot_slicer(self, slicer_id: int) -> None:
        """Delete PivotSlicer ``slicer_id`` and refresh linked PivotTables if filtered."""
        info = self._wb.get_pivot_slicer(int(slicer_id))
        sheets = self._slicer_affected_sheets(info)
        had_filter = info.get("selected_items") is not None
        self._wb.delete_pivot_slicer(int(slicer_id))
        self._emit_pivot_mutation(sheets, emit_cells=had_filter)

    def update_pivot_slicer(
        self,
        slicer_id: int,
        *,
        x: float | None = None,
        y: float | None = None,
        width: float | None = None,
        height: float | None = None,
        placement: str | int | None = None,
        anchor: dict[str, Any] | None = None,
        caption: str | None = None,
        column_count: int | None = None,
        row_height_emu: int | None = None,
        cross_filter: str | int | None = None,
        sort_order: str | int | None = None,
        style_name: Any = _UNSET,
        target_pivot_ids: list[int] | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Update PivotSlicer geometry, caption, columns, or layout (undoable)."""
        clear_style = style_name is None
        style_val = None if style_name is _UNSET or style_name is None else str(style_name)
        sl = self._wb.update_pivot_slicer(
            int(slicer_id),
            x=x,
            y=y,
            width=width,
            height=height,
            placement=placement,
            anchor=anchor,
            caption=caption,
            column_count=column_count,
            row_height_emu=row_height_emu,
            cross_filter=cross_filter,
            sort_order=sort_order,
            style_name=style_val,
            clear_style_name=clear_style,
            target_pivot_ids=target_pivot_ids,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        canonical = self._find_canonical_sheet(sl.get("sheet", "")) or self._active_sheet
        self._record_undoable_mutation()
        self.pivots_changed.emit(canonical)
        self._emit_undo_state()
        return sl

    # ------------------------------------------------------------------
    # PivotTable Timeline Slicers (Phase 11C)
    # ------------------------------------------------------------------

    def create_pivot_timeline(
        self,
        *,
        field_name: str,
        sheet: str | None = None,
        pivot_id: int | None = None,
        cache_id: int | None = None,
        name: str | None = None,
        caption: str | None = None,
        target_pivot_ids: list[int] | None = None,
        granularity: str | int | None = None,
        style_name: str | None = None,
        x: float = 400.0,
        y: float = 20.0,
        width: float = 280.0,
        height: float = 130.0,
        placement: str | int | None = None,
        anchor: dict[str, Any] | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Create a PivotTable Timeline slicer (``xlTimeline``) bound to a date field."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        tl = self._wb.create_pivot_timeline(
            field_name,
            target_sheet,
            pivot_id=None if pivot_id is None else int(pivot_id),
            cache_id=None if cache_id is None else int(cache_id),
            name=name,
            caption=caption,
            target_pivot_ids=target_pivot_ids,
            granularity=granularity,
            style_name=style_name,
            x=float(x),
            y=float(y),
            width=float(width),
            height=float(height),
            placement=placement,
            anchor=anchor,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        self._emit_pivot_mutation({tl.get("sheet", target_sheet)}, emit_cells=False)
        return tl

    def get_pivot_timeline(
        self,
        timeline_id: int,
        *,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Return metadata and period buckets for Timeline ``timeline_id``."""
        return self._wb.get_pivot_timeline(
            int(timeline_id),
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )

    def list_pivot_timelines(
        self,
        sheet: str | None = None,
        *,
        all_sheets: bool = False,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> list[dict[str, Any]]:
        """List PivotTimelines on ``sheet`` (active sheet by default, or all sheets)."""
        target = None if all_sheets else (sheet if sheet is not None else self._active_sheet)
        return self._wb.list_pivot_timelines(
            target,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )

    def get_timeline_snapshot(self, timeline_id: int) -> dict[str, Any]:
        """Return current granularity, date bounds, and buckets for ``timeline_id``."""
        return self._wb.get_timeline_snapshot(int(timeline_id))

    def set_timeline_selection(
        self,
        timeline_id: int,
        start_date: str | None = None,
        end_date: str | None = None,
        *,
        granularity: str | int | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Set date range and/or granularity on Timeline ``timeline_id`` and refresh PivotTables."""
        tl = self._wb.set_timeline_selection(
            int(timeline_id),
            start_date=start_date,
            end_date=end_date,
            granularity=granularity,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        self._emit_pivot_mutation(self._pivot_control_affected_sheets(tl), emit_cells=True)
        return tl

    def clear_timeline_filter(
        self,
        timeline_id: int,
        *,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Clear active date selection on Timeline ``timeline_id`` and refresh PivotTables."""
        tl = self._wb.clear_timeline_filter(
            int(timeline_id),
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        self._emit_pivot_mutation(self._pivot_control_affected_sheets(tl), emit_cells=True)
        return tl

    def delete_pivot_timeline(self, timeline_id: int) -> None:
        """Delete PivotTimeline ``timeline_id`` and refresh linked PivotTables if filtered."""
        info = self._wb.get_pivot_timeline(int(timeline_id))
        sheets = self._pivot_control_affected_sheets(info)
        had_filter = info.get("start_date") is not None or info.get("end_date") is not None
        self._wb.delete_pivot_timeline(int(timeline_id))
        self._emit_pivot_mutation(sheets, emit_cells=had_filter)

    def update_pivot_timeline(
        self,
        timeline_id: int,
        *,
        x: float | None = None,
        y: float | None = None,
        width: float | None = None,
        height: float | None = None,
        placement: str | int | None = None,
        anchor: dict[str, Any] | None = None,
        caption: str | None = None,
        granularity: str | int | None = None,
        start_date: str | None = None,
        end_date: str | None = None,
        clear_selection: bool = False,
        style_name: Any = _UNSET,
        target_pivot_ids: list[int] | None = None,
        default_col_px: float = 64.0,
        default_row_px: float = 20.0,
    ) -> dict[str, Any]:
        """Update PivotTimeline geometry, caption, granularity, or style (undoable)."""
        clear_style = style_name is None
        style_val = None if style_name is _UNSET or style_name is None else str(style_name)
        tl = self._wb.update_pivot_timeline(
            int(timeline_id),
            x=x,
            y=y,
            width=width,
            height=height,
            placement=placement,
            anchor=anchor,
            caption=caption,
            granularity=granularity,
            start_date=start_date,
            end_date=end_date,
            clear_selection=clear_selection,
            style_name=style_val,
            clear_style_name=clear_style,
            target_pivot_ids=target_pivot_ids,
            default_col_px=float(default_col_px),
            default_row_px=float(default_row_px),
        )
        canonical = self._find_canonical_sheet(tl.get("sheet", "")) or self._active_sheet
        self._record_undoable_mutation()
        self.pivots_changed.emit(canonical)
        self._emit_undo_state()
        return tl

    def set_pivot_item_detail(
        self,
        pivot_id: int,
        field_name: str,
        item_label: str,
        show_detail: bool | None = None,
    ) -> dict[str, Any]:
        """Expand (``show_detail=True``), collapse (``False``), or toggle (``None``) a Pivot item."""
        pt = self._wb.set_pivot_item_detail(
            int(pivot_id),
            str(field_name),
            str(item_label),
            show_detail=show_detail,
        )
        self._emit_pivot_mutation({pt.get("sheet", self._active_sheet)}, emit_cells=True)
        return pt

    def drill_down_pivot_cell(
        self,
        pivot_id: int,
        coord: tuple[int, int] | str,
        *,
        switch: bool = True,
    ) -> dict[str, Any]:
        """Materialize underlying PivotCache records into a new Detail worksheet with ExcelTable."""
        res = dict(self._wb.drill_down_pivot_cell(int(pivot_id), coord))
        detail_sheet = str(res.get("sheet_name") or res.get("sheet") or "")
        if detail_sheet:
            res.setdefault("sheet", detail_sheet)
            res.setdefault("sheet_name", detail_sheet)
        self._record_undoable_mutation()
        self._emit_undo_state()
        self.sheets_modified.emit()
        if detail_sheet:
            if switch:
                self.set_active_sheet(detail_sheet)
            self.cells_changed.emit(detail_sheet)
        return res

    # ------------------------------------------------------------------
    # Sparklines (Phase 6)
    # ------------------------------------------------------------------

    def _emit_sparkline_mutation(self, target_sheet: str) -> None:
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.sparklines_changed.emit(canonical)
        self._emit_undo_state()

    def create_sparkline_group(
        self,
        data_range: str | tuple[int, int, int, int],
        location_range: str | tuple[int, int, int, int],
        *,
        sheet: str | None = None,
        spark_type: str | int = "line",
        min_axis_type: str | int = "individual",
        max_axis_type: str | int = "individual",
        manual_min: float | None = None,
        manual_max: float | None = None,
        display_blanks_as: str | int = "zero",
        line_weight_pt: float = 0.75,
        date_axis: bool = False,
        date_formula: str | None = None,
        right_to_left: bool = False,
        display_x_axis: bool = False,
        display_hidden: bool = False,
        show_markers: bool = False,
        show_high: bool = False,
        show_low: bool = False,
        show_first: bool = False,
        show_last: bool = False,
        show_negative: bool = False,
        colors: dict[str, Any] | None = None,
        orientation: str | None = None,
    ) -> dict[str, Any]:
        """Create an undoable SparklineGroup mapping ``data_range`` to ``location_range``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        grp = self._wb.create_sparkline_group(
            target_sheet,
            data_range,
            location_range,
            spark_type=spark_type,
            min_axis_type=min_axis_type,
            max_axis_type=max_axis_type,
            manual_min=manual_min,
            manual_max=manual_max,
            display_blanks_as=display_blanks_as,
            line_weight_pt=float(line_weight_pt),
            date_axis=bool(date_axis),
            date_formula=date_formula,
            right_to_left=bool(right_to_left),
            display_x_axis=bool(display_x_axis),
            display_hidden=bool(display_hidden),
            show_markers=bool(show_markers),
            show_high=bool(show_high),
            show_low=bool(show_low),
            show_first=bool(show_first),
            show_last=bool(show_last),
            show_negative=bool(show_negative),
            colors=colors,
            orientation=orientation,
        )
        self._emit_sparkline_mutation(grp["sheet"])
        return grp

    def update_sparkline_group(
        self,
        group_id: int,
        *,
        sheet: str | None = None,
        spark_type: str | int | None = None,
        min_axis_type: str | int | None = None,
        max_axis_type: str | int | None = None,
        manual_min: Any = _UNSET,
        manual_max: Any = _UNSET,
        display_blanks_as: str | int | None = None,
        line_weight_pt: float | None = None,
        date_axis: bool | None = None,
        date_formula: Any = _UNSET,
        right_to_left: bool | None = None,
        display_x_axis: bool | None = None,
        display_hidden: bool | None = None,
        show_markers: bool | None = None,
        show_high: bool | None = None,
        show_low: bool | None = None,
        show_first: bool | None = None,
        show_last: bool | None = None,
        show_negative: bool | None = None,
        colors: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Patch properties on an existing SparklineGroup (undoable)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        clear_mmin = manual_min is None
        mmin_val = None if manual_min is _UNSET or manual_min is None else float(manual_min)
        clear_mmax = manual_max is None
        mmax_val = None if manual_max is _UNSET or manual_max is None else float(manual_max)
        clear_df = date_formula is None
        df_val = None if date_formula is _UNSET or date_formula is None else str(date_formula)
        grp = self._wb.update_sparkline_group(
            target_sheet,
            int(group_id),
            spark_type=spark_type,
            min_axis_type=min_axis_type,
            max_axis_type=max_axis_type,
            manual_min=mmin_val,
            clear_manual_min=clear_mmin,
            manual_max=mmax_val,
            clear_manual_max=clear_mmax,
            display_blanks_as=display_blanks_as,
            line_weight_pt=float(line_weight_pt) if line_weight_pt is not None else None,
            date_axis=date_axis,
            date_formula=df_val,
            clear_date_formula=clear_df,
            right_to_left=right_to_left,
            display_x_axis=display_x_axis,
            display_hidden=display_hidden,
            show_markers=show_markers,
            show_high=show_high,
            show_low=show_low,
            show_first=show_first,
            show_last=show_last,
            show_negative=show_negative,
            colors=colors,
        )
        self._emit_sparkline_mutation(grp["sheet"])
        return grp

    def delete_sparkline_group(
        self,
        *,
        sheet: str | None = None,
        group_id: int | None = None,
        location_range: str | tuple[int, int, int, int] | None = None,
    ) -> None:
        """Delete a SparklineGroup by ID or clear sparklines inside ``location_range`` (undoable)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.delete_sparkline_group(
            target_sheet,
            group_id=int(group_id) if group_id is not None else None,
            range=location_range,
        )
        self._emit_sparkline_mutation(target_sheet)

    def list_sparkline_groups(self, sheet: str | None = None) -> list[dict[str, Any]]:
        """Return all SparklineGroups on ``sheet`` (defaults to active sheet)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return list(self._wb.list_sparkline_groups(target_sheet))

    def evaluate_sparkline_viewport(
        self,
        r0: int = 0,
        c0: int = 0,
        r1: int = 100,
        c1: int = 50,
        *,
        sheet: str | None = None,
    ) -> dict[tuple[int, int], dict[str, Any]]:
        """Evaluate visible Sparkline cell visuals inside viewport ``[r0..r1, c0..c1]``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return dict(
            self._wb.evaluate_sparkline_viewport(
                target_sheet, int(r0), int(c0), int(r1), int(c1)
            )
        )

    # ---- Phase 7: Page Setup, Page Breaks, Header/Footer & Sheet Views ----

    @staticmethod
    def list_paper_sizes() -> list[dict[str, Any]]:
        """Return all 42 TypeLib ``XlPaperSize`` entries with inch dimensions."""
        return list(PyWorkbook.list_paper_sizes())

    def get_page_setup(self, sheet: str | None = None) -> dict[str, Any]:
        """Return full ``PageSetupSpec`` dictionary for ``sheet``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return dict(self._wb.get_page_setup(target_sheet))

    def set_page_setup(
        self,
        patch: dict[str, Any] | str,
        *,
        sheet: str | None = None,
    ) -> None:
        """Apply partial ``PageSetupPatch`` (dict or JSON) to ``sheet`` (undoable)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        payload = patch if isinstance(patch, str) else json.dumps(patch)
        self._wb.set_page_setup(target_sheet, payload)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.page_setup_changed.emit(canonical)
        self._emit_undo_state()

    def get_header_footer_picture(self, slot: str, *, sheet: str | None = None) -> dict[str, Any] | None:
        """Picture of a header (``LH``/``CH``/``RH``) or footer (``LF``/``CF``/``RF``) section, or None."""
        return self._wb.get_sheet_header_footer_picture(sheet or self._active_sheet, slot)

    def set_header_footer_picture(
        self,
        slot: str,
        image: bytes | None,
        *,
        width_pt: float | None = None,
        height_pt: float | None = None,
        extension: str | None = None,
        title: str | None = None,
        sheet: str | None = None,
    ) -> None:
        """Give a header or footer section its picture, or take it away with ``image=None`` (undoable)."""
        target = sheet or self._active_sheet
        self._wb.set_sheet_header_footer_picture(
            target, slot, image, extension=extension, width_pt=width_pt, height_pt=height_pt, title=title
        )
        self._record_undoable_mutation()
        self.page_setup_changed.emit(target)
        self._emit_undo_state()

    def selected_sheets(self) -> list[str]:
        """The sheets chosen together with Ctrl or Shift on their tabs, in tab order; else the active sheet."""
        group = [n for n in self.visible_sheet_names() if n in self._sheet_group]
        return group if self._active_sheet in group else [self._active_sheet]

    def select_sheets(self, names: list[str]) -> None:
        """Choose several sheets; they are printed together. The active sheet always belongs to them."""
        self._sheet_group = {*names, self._active_sheet} if names else set()
        self.sheet_group_changed.emit()

    def format_header_footer(
        self,
        page: int,
        total_pages: int,
        *,
        workbook_name: str | None = None,
        file_path: str | None = None,
        now: tuple[int, int, int, int, int, int] | None = None,
        page_sequence: int | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Expand header/footer token codes (`&L`/`&C`/`&R`, `&P`/`&N`/`&D`/`&T`/`&F`/`&A`/`&Z`) for ``page``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        resolved_path = file_path if file_path is not None else self._current_file_path
        if workbook_name is not None:
            wb_name = workbook_name
        elif resolved_path:
            wb_name = Path(resolved_path).name
        else:
            wb_name = "Book1.xlsx"
        return dict(
            self._wb.format_header_footer(
                target_sheet,
                int(page),
                int(total_pages),
                workbook_name=wb_name,
                file_path=resolved_path,
                now=now,
                page_sequence=None if page_sequence is None else int(page_sequence),
            )
        )

    def get_print_area(self, sheet: str | None = None) -> list[tuple[int, int, int, int]]:
        """Return ``_xlnm.Print_Area`` rectangles ``(r0, c0, r1, c1)`` on ``sheet``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return list(self._wb.get_print_area(target_sheet))

    def set_print_area(
        self,
        areas: list[tuple[int, int, int, int]] | str | None,
        *,
        sheet: str | None = None,
    ) -> None:
        """Set or clear ``_xlnm.Print_Area`` on ``sheet`` (undoable)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        parsed: list[tuple[int, int, int, int]] | None
        if areas is None:
            parsed = None
        elif isinstance(areas, str):
            raw_parsed = self._wb.parse_print_area_str(target_sheet, areas)
            parsed = raw_parsed if raw_parsed else None
        else:
            parsed = [
                (int(r0), int(c0), int(r1), int(c1)) for r0, c0, r1, c1 in areas
            ]
        self._wb.set_print_area(target_sheet, parsed)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.defined_names_changed.emit()
        self.page_setup_changed.emit(canonical)
        self._emit_undo_state()

    def get_print_titles(self, sheet: str | None = None) -> dict[str, Any]:
        """Return ``{"row_range": (r0, r1) | None, "col_range": (c0, c1) | None}``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return dict(self._wb.get_print_titles(target_sheet))

    def set_print_titles(
        self,
        *,
        row_range: tuple[int, int] | None = None,
        col_range: tuple[int, int] | None = None,
        sheet: str | None = None,
    ) -> None:
        """Set or clear ``_xlnm.Print_Titles`` on ``sheet`` (undoable)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        rr = (int(row_range[0]), int(row_range[1])) if row_range is not None else None
        cr = (int(col_range[0]), int(col_range[1])) if col_range is not None else None
        self._wb.set_print_titles(target_sheet, row_range=rr, col_range=cr)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.defined_names_changed.emit()
        self.page_setup_changed.emit(canonical)
        self._emit_undo_state()

    def get_page_breaks(self, sheet: str | None = None) -> dict[str, list[int]]:
        """Return manual and automatic row/column page breaks for ``sheet``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return dict(self._wb.get_page_breaks(target_sheet))

    def set_manual_page_break(
        self,
        axis: str,
        index: int,
        *,
        enabled: bool | None = None,
        sheet: str | None = None,
    ) -> None:
        """Add, remove, or toggle a manual row/column page break (undoable)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.set_manual_page_break(target_sheet, axis, int(index), enabled=enabled)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.page_setup_changed.emit(canonical)
        self._emit_undo_state()

    def reset_all_page_breaks(self, sheet: str | None = None) -> None:
        """Remove all manual row and column page breaks on ``sheet`` (undoable)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.reset_all_page_breaks(target_sheet)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.page_setup_changed.emit(canonical)
        self._emit_undo_state()

    def compute_print_pages(
        self,
        sheet: str | None = None,
        *,
        print_areas: list[tuple[int, int, int, int]] | None = None,
    ) -> dict[str, Any]:
        """Compute print pagination pages, breaks, and effective scale for ``sheet``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        if print_areas is None:
            return dict(self._wb.compute_print_pages(target_sheet))
        norm = [(int(r0), int(c0), int(r1), int(c1)) for r0, c0, r1, c1 in print_areas]
        return dict(self._wb.compute_print_pages(target_sheet, print_areas=norm))

    def get_window_view(self, sheet: str | None = None) -> dict[str, Any]:
        """Return ``{"view_mode", "view_mode_code", "show_gridlines", "show_headings", "right_to_left"}``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return dict(self._wb.get_window_view(target_sheet))

    def set_window_view(
        self,
        *,
        view_mode: str | int | None = None,
        show_gridlines: bool | None = None,
        show_headings: bool | None = None,
        right_to_left: bool | None = None,
        sheet: str | None = None,
    ) -> None:
        """Update sheet ``view_mode``, ``show_gridlines``, ``show_headings``, and/or ``right_to_left`` (undoable)."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.set_window_view(
            target_sheet,
            view_mode=view_mode,
            show_gridlines=show_gridlines,
            show_headings=show_headings,
            right_to_left=right_to_left,
        )
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.view_mode_changed.emit(canonical)
        if right_to_left is not None:
            self.dimensions_changed.emit(canonical)
            self.style_changed.emit(canonical)
        self._emit_undo_state()

    def get_right_to_left(self, sheet: str | None = None) -> bool:
        return bool(self.get_window_view(sheet).get("right_to_left", False))

    def set_right_to_left(self, rtl: bool, *, sheet: str | None = None) -> None:
        self.set_window_view(right_to_left=bool(rtl), sheet=sheet)

    def get_view_mode(self, sheet: str | None = None) -> str:
        return str(self.get_window_view(sheet)["view_mode"])

    def set_view_mode(self, view_mode: str | int, *, sheet: str | None = None) -> None:
        self.set_window_view(view_mode=view_mode, sheet=sheet)

    def get_show_gridlines(self, sheet: str | None = None) -> bool:
        return bool(self.get_window_view(sheet)["show_gridlines"])

    def set_show_gridlines(self, show: bool, *, sheet: str | None = None) -> None:
        self.set_window_view(show_gridlines=bool(show), sheet=sheet)

    def get_show_headings(self, sheet: str | None = None) -> bool:
        return bool(self.get_window_view(sheet)["show_headings"])

    def set_show_headings(self, show: bool, *, sheet: str | None = None) -> None:
        self.set_window_view(show_headings=bool(show), sheet=sheet)

    def list_custom_views(self) -> list[dict[str, Any]]:
        """List saved Custom Views in this workbook."""
        return [dict(v) for v in self._wb.list_custom_views()]

    def save_custom_view(
        self,
        name: str,
        *,
        include_print_settings: bool = True,
        include_hidden_rows_cols_filter: bool = True,
        active_sheet: str | None = None,
        sheet_ui_meta: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Capture and save a named Custom View (undoable)."""
        cur_active = active_sheet if active_sheet is not None else self._active_sheet
        saved = self._wb.save_custom_view(
            str(name),
            cur_active,
            include_print_settings=bool(include_print_settings),
            include_hidden_rows_cols_filter=bool(include_hidden_rows_cols_filter),
            sheet_ui_meta=sheet_ui_meta,
        )
        self._record_undoable_mutation()
        self.custom_views_changed.emit()
        self._emit_undo_state()
        return dict(saved)

    def show_custom_view(self, name: str) -> dict[str, Any]:
        """Apply a saved Custom View across matching worksheets (undoable)."""
        applied = self._wb.show_custom_view(str(name))
        self._record_undoable_mutation()
        for sname in self._wb.sheet_names():
            self.dimensions_changed.emit(sname)
            self.style_changed.emit(sname)
            self.freeze_panes_changed.emit(sname)
            self.split_panes_changed.emit(sname)
            self.view_mode_changed.emit(sname)
            self.filters_changed.emit(sname)
            self.page_setup_changed.emit(sname)
            self.cells_changed.emit(sname)
        self.custom_views_changed.emit()
        target_active = str(applied.get("active_sheet") or "").strip()
        if target_active and self._find_canonical_sheet(target_active) is not None:
            self.set_active_sheet(target_active)
        self._emit_undo_state()
        return dict(applied)

    def delete_custom_view(self, name: str) -> None:
        """Delete a named Custom View (undoable)."""
        self._wb.delete_custom_view(str(name))
        self._record_undoable_mutation()
        self.custom_views_changed.emit()
        self._emit_undo_state()

    # ------------------------------------------------------------------
    # Protection & Encryption (Phase 7 Task 2)
    # ------------------------------------------------------------------

    @property
    def has_encryption_password(self) -> bool:
        """Return ``True`` when the workbook will save encrypted unless cleared."""
        return self._encryption_password is not None

    def set_encryption_password(self, password: str | None) -> None:
        """Set or clear the OOXML Agile AES-256 encryption password used on save."""
        self._ensure_writable()
        clean = str(password) if password else None
        if clean == self._encryption_password:
            return
        self._encryption_password = clean
        self._set_dirty(True)
        self.protection_changed.emit(self._active_sheet)
        self.encryption_changed.emit(self._encryption_password)

    def get_cell_protection(
        self,
        row_or_sheet: int | str,
        col_or_row: int,
        col: int | None = None,
        *,
        sheet: str | None = None,
    ) -> dict[str, bool]:
        target_sheet, r, c, _ = self._resolve_cell_args(row_or_sheet, col_or_row, col, sheet)
        return dict(self._wb.get_cell_protection(target_sheet, r, c))

    def set_cell_protection(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        *,
        locked: bool | None = None,
        hidden: bool | None = None,
        sheet: str | None = None,
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        nr0, nc0, nr1, nc1 = _normalize_range(r0, c0, r1, c1)
        self._wb.set_cell_protection(
            target_sheet,
            nr0,
            nc0,
            nr1,
            nc1,
            locked=locked,
            hidden=hidden,
        )
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.style_changed.emit(canonical)
        self.protection_changed.emit(canonical)
        self._emit_undo_state()

    def is_cell_editable(
        self,
        row_or_sheet: int | str,
        col_or_row: int,
        col: int | None = None,
        *,
        sheet: str | None = None,
    ) -> bool:
        if self._read_only and self._read_only_bypass_depth == 0:
            return False
        target_sheet, r, c, _ = self._resolve_cell_args(row_or_sheet, col_or_row, col, sheet)
        return bool(self._wb.is_cell_editable(target_sheet, r, c))

    def is_cell_formula_hidden(
        self,
        row_or_sheet: int | str,
        col_or_row: int,
        col: int | None = None,
        *,
        sheet: str | None = None,
    ) -> bool:
        target_sheet, r, c, _ = self._resolve_cell_args(row_or_sheet, col_or_row, col, sheet)
        return bool(self._wb.is_cell_formula_hidden(target_sheet, r, c))

    def protect_sheet(
        self,
        *,
        sheet: str | None = None,
        password: str | None = None,
        legacy_hash: bool = False,
        objects: bool = True,
        scenarios: bool = True,
        allow_select_locked_cells: bool = True,
        allow_select_unlocked_cells: bool = True,
        allow_format_cells: bool = False,
        allow_format_columns: bool = False,
        allow_format_rows: bool = False,
        allow_insert_columns: bool = False,
        allow_insert_rows: bool = False,
        allow_insert_hyperlinks: bool = False,
        allow_delete_columns: bool = False,
        allow_delete_rows: bool = False,
        allow_sort: bool = False,
        allow_auto_filter: bool = False,
        allow_pivot_tables: bool = False,
        protect_contents: bool = True,
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.protect_sheet(
            target_sheet,
            password=password,
            legacy_hash=bool(legacy_hash),
            objects=bool(objects),
            scenarios=bool(scenarios),
            allow_select_locked_cells=bool(allow_select_locked_cells),
            allow_select_unlocked_cells=bool(allow_select_unlocked_cells),
            allow_format_cells=bool(allow_format_cells),
            allow_format_columns=bool(allow_format_columns),
            allow_format_rows=bool(allow_format_rows),
            allow_insert_columns=bool(allow_insert_columns),
            allow_insert_rows=bool(allow_insert_rows),
            allow_insert_hyperlinks=bool(allow_insert_hyperlinks),
            allow_delete_columns=bool(allow_delete_columns),
            allow_delete_rows=bool(allow_delete_rows),
            allow_sort=bool(allow_sort),
            allow_auto_filter=bool(allow_auto_filter),
            allow_pivot_tables=bool(allow_pivot_tables),
            protect_contents=bool(protect_contents),
        )
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.protection_changed.emit(canonical)
        self._emit_undo_state()

    def unprotect_sheet(
        self,
        password: str | None = None,
        *,
        sheet: str | None = None,
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.unprotect_sheet(target_sheet, password=password)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.protection_changed.emit(canonical)
        self._emit_undo_state()

    def set_protected_ranges(
        self,
        ranges: list[dict[str, Any]],
        *,
        sheet: str | None = None,
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.set_protected_ranges(target_sheet, ranges)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.protection_changed.emit(canonical)
        self._emit_undo_state()

    def get_protected_ranges(self, sheet: str | None = None) -> list[dict[str, Any]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return [dict(item) for item in self._wb.get_protected_ranges(target_sheet)]

    def unlock_protected_range(
        self,
        title: str,
        password: str,
        *,
        sheet: str | None = None,
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.unlock_protected_range(target_sheet, title, password)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self.protection_changed.emit(canonical)

    def protect_workbook(
        self,
        *,
        password: str | None = None,
        lock_structure: bool = True,
        lock_windows: bool = False,
        lock_revision: bool = False,
        legacy_hash: bool = False,
    ) -> None:
        self._wb.protect_workbook(
            password=password,
            lock_structure=bool(lock_structure),
            lock_windows=bool(lock_windows),
            lock_revision=bool(lock_revision),
            legacy_hash=bool(legacy_hash),
        )
        self._record_undoable_mutation()
        self.protection_changed.emit(self._active_sheet)
        self._emit_undo_state()

    def unprotect_workbook(self, password: str | None = None) -> None:
        self._wb.unprotect_workbook(password=password)
        self._record_undoable_mutation()
        self.protection_changed.emit(self._active_sheet)
        self._emit_undo_state()

    def set_file_sharing(
        self,
        *,
        read_only_recommended: bool = False,
        user_name: str | None = None,
        password: str | None = None,
        legacy_hash: bool = False,
    ) -> None:
        self._wb.set_file_sharing(
            read_only_recommended=bool(read_only_recommended),
            user_name=user_name,
            password=password,
            legacy_hash=bool(legacy_hash),
        )
        self._record_non_undoable_mutation()
        self.protection_changed.emit(self._active_sheet)
        self._emit_undo_state()

    def clear_file_sharing(self) -> None:
        self._wb.clear_file_sharing()
        self._record_non_undoable_mutation()
        self.protection_changed.emit(self._active_sheet)
        self._emit_undo_state()

    def get_protection_status(self, sheet: str | None = None) -> dict[str, Any]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return dict(self._wb.get_protection_status(target_sheet))

    def get_cell_hyperlink(
        self, row: int, col: int, sheet: str | None = None
    ) -> str | None:
        """Return effective hyperlink target for ``(row, col)``, or ``None``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        link = self._wb.get_cell_hyperlink(target_sheet, int(row), int(col))
        if link:
            return str(link)
        return None

    def get_cell_hyperlink_info(
        self, row: int, col: int, *, sheet: str | None = None
    ) -> dict[str, Any] | None:
        """Return full OOXML ``CellHyperlink`` metadata dict for ``(row, col)``, or ``None``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        info = self._wb.get_cell_hyperlink_info(target_sheet, int(row), int(col))
        return dict(info) if info is not None else None

    def list_cell_hyperlinks(self, sheet: str | None = None) -> list[dict[str, Any]]:
        """List all explicit cell hyperlinks on ``sheet`` sorted by ``(row, col)``."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        return [dict(item) for item in self._wb.list_cell_hyperlinks(target_sheet)]

    def list_viewport_dynamic_hyperlinks(
        self, r0: int, c0: int, r1: int, c1: int, sheet: str | None = None
    ) -> list[tuple[int, int]]:
        """Return ``(row, col)`` coords in ``[r0..r1, c0..c1]`` with active formula/spilled hyperlinks."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        fn = getattr(self._wb, "list_viewport_dynamic_hyperlinks", None)
        if fn is None:
            return []
        return [(int(r), int(c)) for r, c in fn(target_sheet, int(r0), int(c0), int(r1), int(c1))]

    def set_cell_hyperlink(
        self,
        row: int,
        col: int,
        target: str | None = None,
        *,
        location: str | None = None,
        display: str | None = None,
        tooltip: str | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any] | None:
        """Set or remove an undoable OOXML cell hyperlink at ``(row, col)``."""
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        res = self._wb.set_cell_hyperlink(
            target_sheet,
            int(row),
            int(col),
            target=target,
            location=location,
            display=display,
            tooltip=tooltip,
        )
        self._record_undoable_mutation()
        self.hyperlinks_changed.emit(canonical)
        self.cells_changed.emit(canonical)
        self._emit_undo_state()
        return dict(res) if res is not None else None

    def remove_cell_hyperlink(
        self, row: int, col: int, *, sheet: str | None = None
    ) -> None:
        """Remove an undoable cell hyperlink at ``(row, col)``."""
        self.set_cell_hyperlink(row, col, target=None, location=None, sheet=sheet)

    def apply_cell_hyperlink_edit(
        self,
        row: int,
        col: int,
        *,
        target: str = "",
        location: str | None = None,
        display: str | None = None,
        tooltip: str | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any] | None:
        """Atomically set cell hyperlink metadata, display text (if non-formula), and link font style."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        r, c = int(row), int(col)
        with self.undo_group("Insert Hyperlink"):
            res = self.set_cell_hyperlink(
                r,
                c,
                target=target,
                location=location,
                display=display,
                tooltip=tooltip,
                sheet=target_sheet,
            )
            raw = self.get_cell_raw(r, c, sheet=target_sheet)
            origin = self.get_spill_origin(r, c, sheet=target_sheet)
            disp_text = (display or "").strip()
            if (
                disp_text
                and not raw.startswith("=")
                and origin is None
                and disp_text != raw
                and self.is_cell_editable(r, c, sheet=target_sheet)
            ):
                cell_input = f"'{disp_text}" if disp_text.startswith("=") else disp_text
                self.set_cell_input(r, c, cell_input, sheet=target_sheet)
            prot = self.get_protection_status(target_sheet)
            can_format = (not prot.get("sheet_protected", False)) or bool(
                (prot.get("sheet_protection") or {}).get("allow_format_cells", False)
            )
            if can_format:
                cur_style = self.get_cell_style(r, c, sheet=target_sheet)
                font_patch: dict[str, Any] = {}
                if cur_style["font"].get("color_rgb") is None:
                    font_patch["color_rgb"] = 0x0563C1
                if cur_style["font"].get("underline", "none") == "none":
                    font_patch["underline"] = "single"
                if font_patch:
                    self.apply_style_range(
                        r, c, r, c, {"font": font_patch}, sheet=target_sheet
                    )
        return res

    def clear_ranges(
        self,
        mode: str = "contents",
        ranges: list[tuple[int, int, int, int]] | None = None,
        *,
        sheet: str | None = None,
    ) -> None:
        """Clear ``all``, ``formats``, ``contents``, ``comments``, or ``hyperlinks`` across ``ranges``."""
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        norm_mode = mode.strip().lower()
        if norm_mode not in ("all", "formats", "contents", "comments", "hyperlinks"):
            raise ValueError(f"Unsupported clear mode: {mode!r}")
        raw_ranges = ranges if ranges is not None else self._selection_ranges
        target_ranges = [_normalize_range(*rng) for rng in raw_ranges]
        if not target_ranges:
            return

        with self.undo_group(f"Clear {norm_mode.title()}"):
            if norm_mode in ("contents", "all"):
                bounds = self._wb.used_range(canonical)
                if bounds is not None:
                    (ur0, uc0), (ur1, uc1) = bounds
                    edits: list[tuple[int, int, str]] = []
                    seen: set[tuple[int, int]] = set()
                    for r0, c0, r1, c1 in target_ranges:
                        ir0, ir1 = max(r0, ur0), min(r1, ur1)
                        ic0, ic1 = max(c0, uc0), min(c1, uc1)
                        if ir0 > ir1 or ic0 > ic1:
                            continue
                        for r, c, _d, _n in self.iter_non_empty_cells(ir0, ic0, ir1, ic1, sheet=canonical):
                            if (r, c) not in seen:
                                seen.add((r, c))
                                edits.append((r, c, ""))
                    if edits:
                        self.set_range_inputs(edits, sheet=canonical)
            if norm_mode in ("formats", "all"):
                self.apply_style_ranges(
                    target_ranges, self._wb.get_style_json_by_id(0), sheet=canonical
                )
            if norm_mode in ("comments", "all"):
                for cm in self.list_comments(canonical):
                    cr, cc = int(cm["row"]), int(cm["col"])
                    if any(r0 <= cr <= r1 and c0 <= cc <= c1 for r0, c0, r1, c1 in target_ranges):
                        self.delete_comment(cr, cc, sheet=canonical)
            if norm_mode in ("hyperlinks", "all"):
                for hl in self.list_cell_hyperlinks(canonical):
                    hr, hc = int(hl["row"]), int(hl["col"])
                    if any(r0 <= hr <= r1 and c0 <= hc <= c1 for r0, c0, r1, c1 in target_ranges):
                        self.remove_cell_hyperlink(hr, hc, sheet=canonical)

    def apply_border_preset(
        self,
        preset: str,
        ranges: list[tuple[int, int, int, int]] | None = None,
        *,
        sheet: str | None = None,
    ) -> None:
        """Apply Excel Ribbon border presets cleanly across selected rectangles."""
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        raw_ranges = ranges if ranges is not None else self._selection_ranges
        target_ranges = [_normalize_range(*rng) for rng in raw_ranges]
        if not target_ranges:
            return
        key = preset.strip().lower()
        no_edge = {"line_style": "none", "weight": "thin", "color_rgb": None}
        thin_edge = {"line_style": "continuous", "weight": "thin", "color_rgb": 0x000000}
        thick_edge = {"line_style": "continuous", "weight": "thick", "color_rgb": 0x000000}
        double_edge = {"line_style": "double", "weight": "thin", "color_rgb": 0x000000}

        with self.undo_group("Borders"):
            for r0, c0, r1, c1 in target_ranges:
                if key == "none":
                    self.apply_style_range(
                        r0,
                        c0,
                        r1,
                        c1,
                        {
                            "borders": {
                                "left": no_edge,
                                "right": no_edge,
                                "top": no_edge,
                                "bottom": no_edge,
                                "diagonal_down": no_edge,
                                "diagonal_up": no_edge,
                            }
                        },
                        sheet=canonical,
                    )
                elif key == "all":
                    self.apply_style_range(
                        r0,
                        c0,
                        r1,
                        c1,
                        {
                            "borders": {
                                "left": thin_edge,
                                "right": thin_edge,
                                "top": thin_edge,
                                "bottom": thin_edge,
                            }
                        },
                        sheet=canonical,
                    )
                elif key in ("outside", "box", "thick_outside"):
                    edge = thick_edge if key == "thick_outside" else thin_edge
                    if r0 == r1 and c0 == c1:
                        self.apply_style_range(
                            r0,
                            c0,
                            r1,
                            c1,
                            {"borders": {"left": edge, "right": edge, "top": edge, "bottom": edge}},
                            sheet=canonical,
                        )
                    else:
                        self.apply_style_range(r0, c0, r0, c1, {"borders": {"top": edge}}, sheet=canonical)
                        self.apply_style_range(r1, c0, r1, c1, {"borders": {"bottom": edge}}, sheet=canonical)
                        self.apply_style_range(r0, c0, r1, c0, {"borders": {"left": edge}}, sheet=canonical)
                        self.apply_style_range(r0, c1, r1, c1, {"borders": {"right": edge}}, sheet=canonical)
                elif key == "bottom":
                    self.apply_style_range(r1, c0, r1, c1, {"borders": {"bottom": thin_edge}}, sheet=canonical)
                elif key == "top":
                    self.apply_style_range(r0, c0, r0, c1, {"borders": {"top": thin_edge}}, sheet=canonical)
                elif key == "left":
                    self.apply_style_range(r0, c0, r1, c0, {"borders": {"left": thin_edge}}, sheet=canonical)
                elif key == "right":
                    self.apply_style_range(r0, c1, r1, c1, {"borders": {"right": thin_edge}}, sheet=canonical)
                elif key == "bottom_double":
                    self.apply_style_range(r1, c0, r1, c1, {"borders": {"bottom": double_edge}}, sheet=canonical)
                elif key == "top_bottom":
                    self.apply_style_range(r0, c0, r0, c1, {"borders": {"top": thin_edge}}, sheet=canonical)
                    self.apply_style_range(r1, c0, r1, c1, {"borders": {"bottom": thin_edge}}, sheet=canonical)
                elif key == "diagonal_down":
                    self.apply_style_range(r0, c0, r1, c1, {"borders": {"diagonal_down": thin_edge}}, sheet=canonical)
                elif key == "diagonal_up":
                    self.apply_style_range(r0, c0, r1, c1, {"borders": {"diagonal_up": thin_edge}}, sheet=canonical)
                elif key == "diagonal_both":
                    self.apply_style_range(
                        r0, c0, r1, c1, {"borders": {"diagonal_down": thin_edge, "diagonal_up": thin_edge}}, sheet=canonical
                    )
                else:
                    raise ValueError(f"Unsupported border preset: {preset!r}")

    def merge_ranges_mode(self, mode: str = "center", *, sheet: str | None = None) -> str:
        """Merge or unmerge current selection via ``center``, ``across``, ``cells``, or ``unmerge``."""
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        r0, c0, r1, c1 = self.selection_range()
        overlapping = [
            m
            for m in self.merged_ranges(canonical)
            if r0 <= m[2] and r1 >= m[0] and c0 <= m[3] and c1 >= m[1]
        ]
        key = mode.strip().lower()
        if key == "unmerge":
            if not overlapping:
                return ""
            self.unmerge_cells(r0, c0, r1, c1, sheet=canonical)
            return "Unmerged cells"
        if key == "across":
            if c0 == c1:
                return ""
            if (r1 - r0 + 1) > 10_000:
                raise ValueError("Selection exceeds the 10,000-row limit for Merge Across.")
            with self.undo_group("Merge Across"):
                if overlapping:
                    self.unmerge_cells(r0, c0, r1, c1, sheet=canonical)
                for rr in range(r0, r1 + 1):
                    self.merge_cells(rr, c0, rr, c1, sheet=canonical)
            return "Merged across"
        if key == "cells":
            if r0 == r1 and c0 == c1:
                return ""
            with self.undo_group("Merge Cells"):
                if overlapping:
                    self.unmerge_cells(r0, c0, r1, c1, sheet=canonical)
                self.merge_cells(r0, c0, r1, c1, sheet=canonical)
            return "Merged cells"
        if overlapping:
            self.unmerge_cells(r0, c0, r1, c1, sheet=canonical)
            return "Unmerged cells"
        if r0 != r1 or c0 != c1:
            with self.undo_group("Merge & Center"):
                self.merge_cells(r0, c0, r1, c1, sheet=canonical)
                self.apply_style_range(
                    r0, c0, r1, c1, {"alignment": {"horizontal": "center"}}, sheet=canonical
                )
            return "Merged and centered cells"
        return ""

    def contiguous_fill_end_row(
        self, r0: int, c0: int, r1: int, c1: int, *, sheet: str | None = None
    ) -> int | None:
        """Resolve Excel double-click fill-handle end row from adjacent guide columns."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        used = self._wb.used_range(canonical)
        if used is None or used[1][0] <= r1:
            return None
        cap_r1 = used[1][0]
        tbl = self.get_table_at(r0, c0, sheet=canonical)
        if tbl is not None:
            tr0, _tc0, tr1, _tc1 = tbl["range"]
            data_end = tr1 - (1 if tbl.get("show_totals") else 0)
            if r1 >= data_end:
                return None
            cap_r1 = min(cap_r1, data_end)
        candidates = [col for col in (c0 - 1, c1 + 1) if 0 <= col < MAX_COLS]
        for gc in candidates:
            rows_present = {
                int(r)
                for r, _c, _d, _n in self.iter_non_empty_cells(
                    r0, gc, cap_r1, gc, sheet=canonical
                )
            }
            if any(rr in rows_present for rr in range(r0, r1 + 1)) and (r1 + 1) in rows_present:
                cur = r1 + 1
                while (cur + 1) in rows_present:
                    cur += 1
                return cur
        return None

    def get_sheet_visibility(self, sheet: str | None = None) -> str:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return str(self._wb.get_sheet_visibility(target_sheet))

    def set_sheet_visibility(
        self,
        visibility: str,
        *,
        sheet: str | None = None,
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._wb.set_sheet_visibility(target_sheet, visibility)
        self._record_non_undoable_mutation()
        if (
            canonical.lower() == self._active_sheet.lower()
            and str(self._wb.get_sheet_visibility(canonical)) != "visible"
        ):
            visible = self.visible_sheet_names()
            if visible:
                all_names = self._wb.sheet_names()
                old_idx = next(
                    (i for i, s in enumerate(all_names) if s.lower() == canonical.lower()),
                    0,
                )
                right = [s for s in all_names[old_idx + 1 :] if s in visible]
                left = [s for s in reversed(all_names[:old_idx]) if s in visible]
                nxt = right[0] if right else (left[0] if left else visible[0])
                self.set_active_sheet(nxt)
        self.sheets_modified.emit()
        self._emit_undo_state()

    def move_sheet(self, new_index: int, *, sheet: str | None = None) -> None:
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.move_sheet(target_sheet, int(new_index))
        self._record_non_undoable_mutation()
        self.sheets_modified.emit()
        self._emit_undo_state()

    def get_tab_color(self, sheet: str | None = None) -> int | None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_tab_color(target_sheet)

    def set_tab_color(
        self,
        color_rgb: int | None = None,
        *,
        sheet: str | None = None,
    ) -> None:
        self._ensure_writable()
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.set_tab_color(
            target_sheet,
            None if color_rgb is None else int(color_rgb),
        )
        self._record_non_undoable_mutation()
        self.sheets_modified.emit()
        self._emit_undo_state()

    def _next_duplicate_sheet_name(self, base_name: str) -> str:
        existing = {s.lower() for s in self._wb.sheet_names()}
        for idx in range(2, 1000):
            suffix = f" ({idx})"
            prefix = base_name[: max(1, 31 - len(suffix))]
            candidate = f"{prefix}{suffix}"
            if candidate.lower() not in existing:
                return candidate
        return self._next_default_sheet_name()

    def _collect_axis_layout(
        self,
        sheet: str,
        total_count: int,
        default_size: float,
        offset_fn: Any,
        uniform_fn: Any,
        get_size_fn: Any,
        is_hidden_fn: Any,
    ) -> tuple[list[tuple[int, int, float]], list[tuple[int, int]]]:
        """Locate all non-default axis size runs and contiguous hidden ranges across a sparse grid."""
        size_runs: list[tuple[int, int, float]] = []
        hidden_runs: list[tuple[int, int]] = []

        def _walk(lo: int, hi: int) -> None:
            count = hi - lo + 1
            uni = uniform_fn(sheet, lo, hi)
            if uni is not None:
                uval = float(uni)
                expected_px = count * uval
                actual_px = float(offset_fn(sheet, hi + 1)) - float(offset_fn(sheet, lo))
                if abs(actual_px - expected_px) < 1e-3:
                    if abs(uval - default_size) > 1e-3:
                        size_runs.append((lo, hi, uval))
                    return
                if uval > 0.0 and abs(actual_px) < 1e-3:
                    if abs(uval - default_size) > 1e-3:
                        size_runs.append((lo, hi, uval))
                    hidden_runs.append((lo, hi))
                    return
            if lo == hi:
                sz = float(get_size_fn(sheet, lo))
                if abs(sz - default_size) > 1e-3:
                    size_runs.append((lo, lo, sz))
                if bool(is_hidden_fn(sheet, lo)):
                    hidden_runs.append((lo, lo))
                return
            mid = (lo + hi) // 2
            _walk(lo, mid)
            _walk(mid + 1, hi)

        _walk(0, total_count - 1)
        merged_sizes: list[tuple[int, int, float]] = []
        for s0, s1, sz in size_runs:
            if merged_sizes and merged_sizes[-1][1] + 1 == s0 and abs(merged_sizes[-1][2] - sz) <= 1e-6:
                merged_sizes[-1] = (merged_sizes[-1][0], s1, sz)
            else:
                merged_sizes.append((s0, s1, sz))
        merged_hidden: list[tuple[int, int]] = []
        for h0, h1 in hidden_runs:
            if merged_hidden and merged_hidden[-1][1] + 1 == h0:
                merged_hidden[-1] = (merged_hidden[-1][0], h1)
            else:
                merged_hidden.append((h0, h1))
        return merged_sizes, merged_hidden

    @staticmethod
    def _coalesce_index_runs(items: list[tuple[int, int]]) -> dict[int, list[tuple[int, int]]]:
        """Group ``(idx, style_id)`` entries into contiguous ``(start, end)`` runs per ``style_id``."""
        by_sid: dict[int, list[tuple[int, int]]] = {}
        for idx, sid in sorted(items):
            if sid == 0:
                continue
            runs = by_sid.setdefault(int(sid), [])
            if runs and runs[-1][1] + 1 == idx:
                runs[-1] = (runs[-1][0], idx)
            else:
                runs.append((idx, idx))
        return by_sid

    def duplicate_sheet(
        self,
        source: str | None = None,
        new_name: str | None = None,
        *,
        switch: bool = True,
    ) -> str:
        """Clone worksheet contents, styles, dimensions, merges, comments, and protection cleanly."""
        src = (
            self._find_canonical_sheet(source)
            if source is not None
            else self._active_sheet
        )
        if src is None:
            raise ValueError(f"Sheet not found: {source}")
        dst_name = (
            new_name.strip()
            if new_name is not None and new_name.strip()
            else self._next_duplicate_sheet_name(src)
        )
        all_before = self._wb.sheet_names()
        src_idx = next(
            (i for i, s in enumerate(all_before) if s.lower() == src.lower()),
            len(all_before) - 1,
        )

        used = self.used_range(src)
        default_sid, row_styles, col_styles = self.get_axis_styles(src)
        style_overrides = self.iter_default_style_overrides(
            0, 0, MAX_ROWS - 1, MAX_COLS - 1, sheet=src
        )
        styled_cells = self.iter_styled_cells(0, 0, MAX_ROWS - 1, MAX_COLS - 1, sheet=src)
        default_row_h = 20.0
        default_col_w = 64.0
        row_size_runs, hidden_row_ranges = self._collect_axis_layout(
            src,
            MAX_ROWS,
            default_row_h,
            lambda sh, r: self._wb.row_y_offset(sh, r, default_row_px=default_row_h),
            self._wb.get_uniform_row_height,
            self._wb.get_row_height,
            self._wb.is_row_hidden,
        )
        col_size_runs, hidden_col_ranges = self._collect_axis_layout(
            src,
            MAX_COLS,
            default_col_w,
            lambda sh, c: self._wb.col_x_offset(sh, c, default_col_px=default_col_w),
            self._wb.get_uniform_col_width,
            self._wb.get_col_width,
            self._wb.is_col_hidden,
        )
        merges = self.merged_ranges(src)
        comments = self.list_comments(src)
        hyperlinks = self.list_cell_hyperlinks(src)
        fr, fc = self.get_freeze_panes(src)
        sr, sc = self.get_split_panes(src)
        sap = self.get_split_active_pane(src)
        wv = self.get_window_view(src)
        ps = self.get_page_setup(src)
        print_rects = self.get_print_area(src)
        tab_rgb = self.get_tab_color(src)
        prot_status = self.get_protection_status(src)
        prot_ranges = self.get_protected_ranges(src)
        cf_rules = self.list_cf_rules(src)
        validations = self.list_validations(src)
        spark_groups = self.list_sparkline_groups(src)
        drawings = self.list_drawings(src)
        charts = self.list_charts(src)
        pivots = self.list_pivot_tables(src)

        sheet_ref_re = re.compile(
            rf"(?:'{re.escape(src.replace(chr(39), chr(39) * 2))}'|\b{re.escape(src)})(?=!)",
            re.IGNORECASE,
        )
        quoted_dst = (
            "'" + dst_name.replace("'", "''") + "'"
            if not re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", dst_name)
            else dst_name
        )

        def _rewrite_src_sheet(text: Any) -> Any:
            if not isinstance(text, str) or "!" not in text:
                return text
            return sheet_ref_re.sub(lambda _m: quoted_dst, text)

        with self.undo_group(f"Duplicate {src}"):
            self.add_sheet(dst_name, switch=False)
            if src_idx + 1 < len(self._wb.sheet_names()):
                self._wb.move_sheet(dst_name, src_idx + 1)

            if default_sid != 0:
                self.apply_style_ranges(
                    [(0, 0, MAX_ROWS - 1, MAX_COLS - 1)],
                    self._wb.get_style_json_by_id(int(default_sid)),
                    sheet=dst_name,
                )
            for sid, runs in self._coalesce_index_runs(row_styles).items():
                self.apply_style_ranges(
                    [(r0, 0, r1, MAX_COLS - 1) for r0, r1 in runs],
                    self._wb.get_style_json_by_id(sid),
                    sheet=dst_name,
                )
            for sid, runs in self._coalesce_index_runs(col_styles).items():
                self.apply_style_ranges(
                    [(0, c0, MAX_ROWS - 1, c1) for c0, c1 in runs],
                    self._wb.get_style_json_by_id(sid),
                    sheet=dst_name,
                )

            by_style: dict[int, list[tuple[int, int]]] = {}
            for r, c, _d, _n, sid, _clr, _kind in styled_cells:
                if sid != 0:
                    by_style.setdefault(int(sid), []).append((r, c))
            for sid, coords in by_style.items():
                self.apply_style_ranges(
                    coalesce_coords_to_ranges(coords, exact_threshold=0),
                    self._wb.get_style_json_by_id(sid),
                    sheet=dst_name,
                )
            if style_overrides:
                self.apply_style_ranges(
                    coalesce_coords_to_ranges(style_overrides, exact_threshold=0),
                    self._wb.get_style_json_by_id(0),
                    sheet=dst_name,
                )

            if used is not None:
                (ur0, uc0), (ur1, uc1) = used
                edits: list[tuple[int, int, str]] = []
                for r, c, _disp, _num in self.iter_non_empty_cells(
                    ur0, uc0, ur1, uc1, sheet=src
                ):
                    spill_origin = self._wb.get_spill_origin(src, r, c)
                    if spill_origin is not None and tuple(spill_origin) != (r, c):
                        continue
                    raw = self._wb.get_cell_raw(src, r, c)
                    if raw:
                        edits.append((r, c, raw))
                if edits:
                    self.set_range_inputs(edits, sheet=dst_name)

            for r0, r1, h in row_size_runs:
                if r0 == r1:
                    self.set_row_height(r0, h, sheet=dst_name)
                else:
                    self.set_row_heights_range(r0, r1, h, sheet=dst_name)
            for hr0, hr1 in hidden_row_ranges:
                self._wb.set_rows_hidden_range(dst_name, hr0, hr1, True)

            for c0, c1, w in col_size_runs:
                if c0 == c1:
                    self.set_col_width(c0, w, sheet=dst_name)
                else:
                    self.set_col_widths_range(c0, c1, w, sheet=dst_name)
            for hc0, hc1 in hidden_col_ranges:
                self._wb.set_cols_hidden_range(dst_name, hc0, hc1, True)

            for mr0, mc0, mr1, mc1 in merges:
                self.merge_cells(mr0, mc0, mr1, mc1, sheet=dst_name)
            for cmt in comments:
                self.set_comment(
                    int(cmt["row"]),
                    int(cmt["col"]),
                    str(cmt.get("text", "")),
                    author=cmt.get("author"),
                    sheet=dst_name,
                )
            for hl in hyperlinks:
                self.set_cell_hyperlink(
                    int(hl["row"]),
                    int(hl["col"]),
                    target=str(hl.get("target") or ""),
                    location=hl.get("location"),
                    display=hl.get("display"),
                    tooltip=hl.get("tooltip"),
                    sheet=dst_name,
                )
            if fr or fc:
                self.set_freeze_panes(fr, fc, sheet=dst_name)
            elif sr or sc:
                self.set_split_panes(sr, sc, active_pane=sap, sheet=dst_name)
            self.set_window_view(
                view_mode=wv["view_mode"],
                show_gridlines=bool(wv["show_gridlines"]),
                show_headings=bool(wv["show_headings"]),
                right_to_left=bool(wv.get("right_to_left", False)),
                sheet=dst_name,
            )
            self.set_page_setup(ps, sheet=dst_name)
            if print_rects:
                pa = ",".join(
                    f"{coord_to_a1(r0, c0)}:{coord_to_a1(r1, c1)}"
                    for r0, c0, r1, c1 in print_rects
                )
                self.set_print_area(pa, sheet=dst_name)
            if tab_rgb is not None:
                self._wb.set_tab_color(dst_name, int(tab_rgb))

            for cf in cf_rules:
                cf_rule = dict(cf)
                for k in ("formula", "formula1", "formula2"):
                    if cf_rule.get(k) is not None:
                        cf_rule[k] = _rewrite_src_sheet(cf_rule[k])
                self.add_cf_rule(
                    cf.get("ranges") or cf["sqref"],
                    cf_rule,
                    priority=int(cf.get("priority", 0)),
                    stop_if_true=bool(cf.get("stop_if_true", False)),
                    sheet=dst_name,
                )

            for dv in validations:
                dv_rule = dict(dv)
                for k in ("formula1", "formula2"):
                    if dv_rule.get(k) is not None:
                        dv_rule[k] = _rewrite_src_sheet(dv_rule[k])
                self.set_validation(
                    dv.get("ranges") or dv["sqref"],
                    dv_rule,
                    sheet=dst_name,
                )

            for sp in spark_groups:
                items = sp.get("items") or []
                if not items:
                    continue
                loc_r0 = min(int(it["row"]) for it in items)
                loc_c0 = min(int(it["col"]) for it in items)
                loc_r1 = max(int(it["row"]) for it in items)
                loc_c1 = max(int(it["col"]) for it in items)
                parsed_bounds: list[tuple[int, int, int, int, str]] = []
                for it in items:
                    df = str(it.get("data_formula") or "").strip().lstrip("=")
                    if "!" in df:
                        d_sh, d_ref = df.rsplit("!", 1)
                        d_sh_clean = d_sh.strip().strip("'").replace("''", "'")
                        if d_sh_clean.lower() == src.lower():
                            d_sh_clean = dst_name
                    else:
                        d_sh_clean = dst_name
                        d_ref = df
                    try:
                        (dr0, dc0), (dr1, dc1) = parse_a1_or_range(d_ref)
                        parsed_bounds.append((dr0, dc0, dr1, dc1, d_sh_clean))
                    except ValueError:
                        continue
                if not parsed_bounds:
                    continue
                d_sh_target = parsed_bounds[0][4]
                d_r0 = min(b[0] for b in parsed_bounds)
                d_c0 = min(b[1] for b in parsed_bounds)
                d_r1 = max(b[2] for b in parsed_bounds)
                d_c1 = max(b[3] for b in parsed_bounds)
                data_ref = f"{coord_to_a1(d_r0, d_c0)}:{coord_to_a1(d_r1, d_c1)}"
                if d_sh_target.lower() != dst_name.lower():
                    q_sh = "'" + d_sh_target.replace("'", "''") + "'"
                    data_ref = f"{q_sh}!{data_ref}"
                orient = "columns" if len(items) > 1 and loc_c1 > loc_c0 and loc_r0 == loc_r1 else None
                self.create_sparkline_group(
                    data_ref,
                    (loc_r0, loc_c0, loc_r1, loc_c1),
                    sheet=dst_name,
                    spark_type=sp.get("spark_type", "line"),
                    min_axis_type=sp.get("min_axis_type", "individual"),
                    max_axis_type=sp.get("max_axis_type", "individual"),
                    manual_min=sp.get("manual_min"),
                    manual_max=sp.get("manual_max"),
                    display_blanks_as=sp.get("display_blanks_as", "zero"),
                    line_weight_pt=float(sp.get("line_weight_pt", 0.75)),
                    date_axis=bool(sp.get("date_axis", False)),
                    date_formula=_rewrite_src_sheet(sp.get("date_formula")),
                    right_to_left=bool(sp.get("right_to_left", False)),
                    display_x_axis=bool(sp.get("display_x_axis", False)),
                    display_hidden=bool(sp.get("display_hidden", False)),
                    show_markers=bool(sp.get("show_markers", False)),
                    show_high=bool(sp.get("show_high", False)),
                    show_low=bool(sp.get("show_low", False)),
                    show_first=bool(sp.get("show_first", False)),
                    show_last=bool(sp.get("show_last", False)),
                    show_negative=bool(sp.get("show_negative", False)),
                    colors=sp.get("colors"),
                    orientation=orient,
                )

            chart_rect_by_cid: dict[int, tuple[float, float, float, float]] = {}
            for drw in drawings:
                dkind = str(drw.get("kind") or "")
                rect = drw.get("rect") or (48.0, 48.0, 120.0, 120.0)
                dx, dy, dw, dh = (float(rect[0]), float(rect[1]), float(rect[2]), float(rect[3]))
                if dkind == "chart" and drw.get("chart_id") is not None:
                    chart_rect_by_cid[int(drw["chart_id"])] = (dx, dy, dw, dh)
                elif dkind in ("shape", "picture"):
                    copied = self.copy_drawing(int(drw["id"]), to_sheet=dst_name, sheet=src)
                    self.update_drawing(int(copied["id"]), name=str(drw.get("name") or ""), sheet=dst_name)

            for ch in charts:
                cid = int(ch["id"])
                cx, cy, cw, ch_h = chart_rect_by_cid.get(cid, (48.0, 48.0, 480.0, 300.0))
                cloned_series = []
                for sr in ch.get("series") or []:
                    sd = dict(sr)
                    for k in ("name_formula", "categories_formula", "values_formula", "x_values_formula", "bubble_sizes_formula"):
                        if sd.get(k) is not None:
                            sd[k] = _rewrite_src_sheet(sd[k])
                    cloned_series.append(sd)
                self.create_chart(
                    chart_type=ch.get("chart_type", "column_clustered"),
                    series=cloned_series or None,
                    x=cx,
                    y=cy,
                    width=cw,
                    height=ch_h,
                    title=ch.get("title"),
                    title_formula=_rewrite_src_sheet(ch.get("title_formula")),
                    show_legend=bool(ch.get("show_legend", True)),
                    legend_pos=ch.get("legend_pos"),
                    plot_visible_only=bool(ch.get("plot_visible_only", True)),
                    display_blanks_as=ch.get("display_blanks_as"),
                    row_col=ch.get("row_col"),
                    source_range=_rewrite_src_sheet(ch.get("source_range")),
                    style_id=ch.get("style_id"),
                    hole_size_pct=int(ch.get("hole_size_pct", 50)),
                    gap_width_pct=ch.get("gap_width_pct"),
                    overlap_pct=ch.get("overlap_pct"),
                    vary_colors=ch.get("vary_colors"),
                    x_axis=ch.get("x_axis"),
                    y_axis=ch.get("y_axis"),
                    secondary_x_axis=ch.get("secondary_x_axis"),
                    secondary_y_axis=ch.get("secondary_y_axis"),
                    sheet=dst_name,
                )

            for pt in pivots:
                tl = pt.get("top_left") or (0, 0)
                self.create_pivot_table(
                    dest_sheet=dst_name,
                    top_left=(int(tl[0]), int(tl[1])),
                    cache_id=int(pt["cache_id"]),
                    fields=pt.get("fields"),
                    data_fields=pt.get("data_fields"),
                    calculated_fields=pt.get("calculated_fields"),
                    calculated_items=pt.get("calculated_items"),
                    row_grand_totals=bool(pt.get("row_grand_totals", True)),
                    col_grand_totals=bool(pt.get("col_grand_totals", True)),
                    compact_layout=bool(pt.get("compact_layout", False)),
                    report_layout=pt.get("report_layout"),
                    repeat_all_labels=bool(pt.get("repeat_all_labels", True)),
                    insert_blank_rows=bool(pt.get("insert_blank_rows", False)),
                    values_in_rows=bool(pt.get("values_in_rows", False)),
                )

            # Apply protection after content/layout clone completes
            if prot_ranges:
                clean_prs = [
                    {"title": str(pr["title"]), "sqref": str(pr["sqref"])}
                    for pr in prot_ranges
                ]
                self.set_protected_ranges(clean_prs, sheet=dst_name)
            if prot_status.get("sheet_protected") or prot_status.get("sheet_protection_active"):
                sp = prot_status.get("sheet_protection") or {}
                self.protect_sheet(
                    sheet=dst_name,
                    password=None,
                    objects=bool(sp.get("objects", True)),
                    scenarios=bool(sp.get("scenarios", True)),
                    allow_select_locked_cells=bool(sp.get("allow_select_locked_cells", True)),
                    allow_select_unlocked_cells=bool(sp.get("allow_select_unlocked_cells", True)),
                    allow_format_cells=bool(sp.get("allow_format_cells", False)),
                    allow_format_columns=bool(sp.get("allow_format_columns", False)),
                    allow_format_rows=bool(sp.get("allow_format_rows", False)),
                    allow_insert_columns=bool(sp.get("allow_insert_columns", False)),
                    allow_insert_rows=bool(sp.get("allow_insert_rows", False)),
                    allow_insert_hyperlinks=bool(sp.get("allow_insert_hyperlinks", False)),
                    allow_delete_columns=bool(sp.get("allow_delete_columns", False)),
                    allow_delete_rows=bool(sp.get("allow_delete_rows", False)),
                    allow_sort=bool(sp.get("allow_sort", False)),
                    allow_auto_filter=bool(sp.get("allow_auto_filter", False)),
                    allow_pivot_tables=bool(sp.get("allow_pivot_tables", False)),
                    protect_contents=bool(sp.get("sheet", True)),
                )

        self._sheet_redo_metadata[dst_name] = {
            "move_after": src,
            "tab_color": tab_rgb,
            "hidden_row_ranges": list(hidden_row_ranges),
            "hidden_col_ranges": list(hidden_col_ranges),
        }
        self.sheets_modified.emit()
        self.dimensions_changed.emit(dst_name)
        self.hyperlinks_changed.emit(dst_name)
        if switch:
            self.set_active_sheet(dst_name)
        return dst_name

    @staticmethod
    def _split_union_parts(expr: str) -> list[str]:
        parts: list[str] = []
        buf: list[str] = []
        in_quotes = False
        depth = 0
        i = 0
        n = len(expr)
        while i < n:
            ch = expr[i]
            if ch == "'":
                buf.append(ch)
                if in_quotes and i + 1 < n and expr[i + 1] == "'":
                    buf.append("'")
                    i += 2
                    continue
                in_quotes = not in_quotes
            elif not in_quotes:
                if ch == "(":
                    depth += 1
                    buf.append(ch)
                elif ch == ")":
                    depth = max(0, depth - 1)
                    buf.append(ch)
                elif ch == "," and depth == 0:
                    tok = "".join(buf).strip()
                    if not tok:
                        raise ValueError(f"Empty union area in reference: {expr!r}")
                    parts.append(tok)
                    buf.clear()
                    i += 1
                    continue
                else:
                    buf.append(ch)
            else:
                buf.append(ch)
            i += 1
        tail = "".join(buf).strip()
        if not tail:
            raise ValueError(f"Empty trailing union area in reference: {expr!r}")
        parts.append(tail)
        return parts

    @staticmethod
    def _split_sheet_and_body(expr: str) -> tuple[str | None, str]:
        text = expr.strip()
        if text.startswith("'"):
            m = re.match(r"^'((?:[^']|'')+)'!(.+)$", text)
            if m:
                return m.group(1).replace("''", "'"), m.group(2).strip()
        if "!" in text:
            sheet_part, body = text.rsplit("!", 1)
            return sheet_part.strip(), body.strip()
        return None, text

    def resolve_reference_targets(
        self,
        reference: str,
        *,
        _default_sheet: str | None = None,
        _depth: int = 0,
    ) -> tuple[str, tuple[int, int], list[tuple[int, int, int, int]]]:
        """Resolve single or comma-union A1/range, ``Sheet!Ref``, DefinedName, or Table name."""
        if _depth > 4:
            raise ValueError(f"Recursive reference limit exceeded: {reference!r}")
        cleaned = reference.strip()
        while cleaned.startswith(("#", "=")):
            cleaned = cleaned[1:].strip()
        if not cleaned:
            raise ValueError("Empty reference")

        parts = self._split_union_parts(cleaned)
        if len(parts) > 1:
            target_sheet: str | None = None
            all_ranges: list[tuple[int, int, int, int]] = []
            for part in parts:
                cur_default = target_sheet if target_sheet is not None else _default_sheet
                sh, _anc, rngs = self.resolve_reference_targets(
                    part,
                    _default_sheet=cur_default,
                    _depth=_depth + 1,
                )
                if target_sheet is None:
                    target_sheet = sh
                elif sh.lower() != target_sheet.lower():
                    raise ValueError(
                        f"Union references across multiple worksheets are unsupported: {reference!r}"
                    )
                all_ranges.extend(rngs)
            assert target_sheet is not None and all_ranges
            return target_sheet, (all_ranges[0][0], all_ranges[0][1]), all_ranges

        sheet_prefix, body = self._split_sheet_and_body(parts[0])
        if sheet_prefix is not None:
            canonical_sheet = self._find_canonical_sheet(sheet_prefix)
            if canonical_sheet is None:
                raise ValueError(f"Sheet not found: {sheet_prefix}")
        else:
            canonical_sheet = _default_sheet if _default_sheet is not None else self._active_sheet

        if self.get_r1c1_mode():
            try:
                (r0, c0), (r1, c1) = parse_r1c1_or_range(body, origin=self._active_cell)
                return canonical_sheet, (r0, c0), [(r0, c0, r1, c1)]
            except ValueError:
                pass

        try:
            (r0, c0), (r1, c1) = parse_a1_or_range(body)
            return canonical_sheet, (r0, c0), [(r0, c0, r1, c1)]
        except ValueError:
            pass

        body_low = body.lower()
        matches = [
            dn
            for dn in self.list_defined_names_detailed()
            if str(dn.get("name", "")).lower() == body_low
        ]
        if matches:
            chosen = next(
                (
                    dn
                    for dn in matches
                    if dn.get("scope") and str(dn["scope"]).lower() == canonical_sheet.lower()
                ),
                None,
            )
            if chosen is None and sheet_prefix is None:
                chosen = next((dn for dn in matches if dn.get("scope") is None), None)
            if chosen is not None:
                ref_formula = str(chosen.get("formula_or_ref", "")).strip()
                scope_sheet = (
                    str(chosen["scope"])
                    if chosen.get("scope") is not None
                    else canonical_sheet
                )
                return self.resolve_reference_targets(
                    ref_formula,
                    _default_sheet=scope_sheet,
                    _depth=_depth + 1,
                )

        if sheet_prefix is None:
            for tbl in self.list_tables():
                tname = str(tbl.get("name", "")).lower()
                tdname = str(tbl.get("display_name", "")).lower()
                if body_low in (tname, tdname):
                    r0, c0, r1, c1 = (int(x) for x in tbl["range"])
                    tbl_sheet = self._find_canonical_sheet(str(tbl["sheet"])) or str(tbl["sheet"])
                    return tbl_sheet, (r0, c0), [(r0, c0, r1, c1)]

        raise ValueError(f"Invalid reference: {reference!r}")

    def format_selection_reference(self) -> str:
        """Return an Excel absolute formula reference for the current selection."""
        prefix = quote_sheet_name(self._active_sheet)
        parts: list[str] = []
        for rng in self._selection_ranges:
            r0, c0, r1, c1 = _normalize_range(*rng)
            start = f"${col_to_letters(c0)}${r0 + 1}"
            if r0 == r1 and c0 == c1:
                parts.append(f"{prefix}!{start}")
            else:
                end = f"${col_to_letters(c1)}${r1 + 1}"
                parts.append(f"{prefix}!{start}:{end}")
        return "=" + ",".join(parts)

    def matching_name_for_selection(self) -> str | None:
        """Return matching in-scope DefinedName or Table name for current selection, if any."""
        active = self._active_sheet
        sel_norm = tuple(sorted(_normalize_range(*rng) for rng in self._selection_ranges))
        if not sel_norm:
            return None
        names = [
            dn
            for dn in self.list_defined_names_detailed()
            if not bool(dn.get("hidden", False))
            and not str(dn.get("name", "")).lower().startswith("_xlnm.")
        ]
        ordered = sorted(
            names,
            key=lambda dn: 0 if (dn.get("scope") and str(dn["scope"]).lower() == active.lower()) else 1,
        )
        for dn in ordered:
            scope = dn.get("scope")
            if scope is not None and str(scope).lower() != active.lower():
                continue
            ref = str(dn.get("formula_or_ref") or dn.get("refers_to") or "").strip()
            if not ref:
                continue
            try:
                tgt_sheet, _, tgt_ranges = self.resolve_reference_targets(
                    ref,
                    _default_sheet=str(scope) if scope is not None else active,
                )
            except ValueError:
                continue
            if tgt_sheet.lower() != active.lower():
                continue
            if tuple(sorted(_normalize_range(*r) for r in tgt_ranges)) == sel_norm:
                return str(dn.get("name", "")) or None
        for tbl in self.list_tables(active):
            tr0, tc0, tr1, tc1 = (int(x) for x in tbl["range"])
            if ((tr0, tc0, tr1, tc1),) == sel_norm:
                name = str(tbl.get("display_name") or tbl.get("name") or "")
                if name:
                    return name
        return None

    def resolve_reference_target(
        self,
        reference: str,
        *,
        _default_sheet: str | None = None,
        _depth: int = 0,
    ) -> tuple[str, tuple[int, int], tuple[int, int, int, int]]:
        """Resolve reference to primary ``(sheet, anchor, range)``."""
        sh, anchor, rngs = self.resolve_reference_targets(
            reference,
            _default_sheet=_default_sheet,
            _depth=_depth,
        )
        return sh, anchor, rngs[0]

    # ------------------------------------------------------------------------
    # Macro Recorder & COM Object Model Support
    # ------------------------------------------------------------------------

    def start_macro_recording(self) -> None:
        was = self._wb.is_macro_recording()
        self._wb.start_macro_recording()
        if not was:
            self.macro_recording_changed.emit(True)

    def stop_macro_recording(self) -> str:
        was = self._wb.is_macro_recording()
        script = str(self._wb.stop_macro_recording())
        if was:
            self.macro_recording_changed.emit(False)
        return script

    def is_macro_recording(self) -> bool:
        return bool(self._wb.is_macro_recording())

    def recorded_macro_actions(self) -> list[dict[str, Any]]:
        return [dict(item) for item in self._wb.recorded_macro_actions()]

    def export_recorded_macro_script(self) -> str:
        return str(self._wb.export_recorded_macro_script())

    def clear_recorded_macro(self) -> None:
        self._wb.clear_recorded_macro()

    def find_end_cell(
        self,
        row: int,
        col: int,
        direction: str | int,
        *,
        sheet: str | None = None,
    ) -> tuple[int, int]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        r, c = self._wb.find_end_cell(target_sheet, int(row), int(col), direction)
        return (int(r), int(c))

    def evaluate_expression(
        self,
        expr: str,
        *,
        sheet: str | None = None,
    ) -> Any:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.evaluate_expression(target_sheet, str(expr))

    def call_worksheet_function(
        self,
        name: str,
        args: list[Any],
        *,
        sheet: str | None = None,
    ) -> Any:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.call_worksheet_function(target_sheet, str(name), list(args))

    # ------------------------------------------------------------------------
    # Power Pivot Relational Data Model & DAX Engine
    # ------------------------------------------------------------------------

    def import_sheet_to_data_model(
        self,
        table_name: str,
        *,
        sheet: str | None = None,
        range_ref: tuple[int, int, int, int] | str,
        has_headers: bool = True,
    ) -> dict[str, Any]:
        """Load a worksheet range into the workbook Data Model with undo support."""
        target_sheet = sheet if sheet is not None else self._active_sheet
        if isinstance(range_ref, str):
            (r0, c0), (r1, c1) = parse_a1_or_range(range_ref)
        else:
            r0, c0, r1, c1 = (int(v) for v in range_ref)
        self._wb.import_sheet_to_data_model(
            str(table_name),
            target_sheet,
            (r0, c0),
            (r1, c1),
            bool(has_headers),
        )
        self._record_undoable_mutation()
        self.data_model_changed.emit()
        self._emit_undo_state()
        return self.get_data_model()

    def add_data_model_table(
        self,
        table_name: str,
        headers: list[str],
        rows: list[list[Any]],
        *,
        source_sheet: str | None = None,
        source_ref: str | None = None,
    ) -> dict[str, Any]:
        """Insert or replace a Data Model table directly from typed Python headers/rows."""
        self._wb.add_data_model_table(
            str(table_name),
            [str(h) for h in headers],
            rows,
            source_sheet=source_sheet,
            source_ref=source_ref,
        )
        self._record_undoable_mutation()
        self.data_model_changed.emit()
        self._emit_undo_state()
        return self.get_data_model()

    def remove_data_model_table(self, table_name: str) -> bool:
        """Remove a table (and its relationships/measures) from the Data Model."""
        removed = bool(self._wb.remove_data_model_table(str(table_name)))
        if removed:
            self._record_undoable_mutation()
            self.data_model_changed.emit()
            self._emit_undo_state()
        return removed

    def add_model_relationship(
        self,
        from_table: str,
        from_column: str,
        to_table: str,
        to_column: str,
        *,
        active: bool = True,
    ) -> dict[str, Any]:
        """Create or update a Many-to-One relationship between Data Model tables."""
        self._wb.add_model_relationship(
            str(from_table),
            str(from_column),
            str(to_table),
            str(to_column),
            bool(active),
        )
        self._record_undoable_mutation()
        self.data_model_changed.emit()
        self._emit_undo_state()
        return self.get_data_model()

    def remove_model_relationship(
        self,
        from_table: str,
        from_column: str,
        to_table: str,
        to_column: str,
    ) -> bool:
        """Delete a relationship between two Data Model columns."""
        removed = bool(
            self._wb.remove_model_relationship(
                str(from_table),
                str(from_column),
                str(to_table),
                str(to_column),
            )
        )
        if removed:
            self._record_undoable_mutation()
            self.data_model_changed.emit()
            self._emit_undo_state()
        return removed

    def set_dax_measure(
        self,
        name: str,
        table: str,
        expression: str,
        *,
        num_format: str | None = None,
    ) -> dict[str, Any]:
        """Create or update a DAX measure in the Data Model."""
        self._wb.set_dax_measure(
            str(name),
            str(table),
            str(expression),
            num_format=num_format,
        )
        self._record_undoable_mutation()
        self.data_model_changed.emit()
        self._emit_undo_state()
        return self.get_data_model()

    def remove_dax_measure(self, name: str) -> bool:
        """Remove a DAX measure from the Data Model."""
        removed = bool(self._wb.remove_dax_measure(str(name)))
        if removed:
            self._record_undoable_mutation()
            self.data_model_changed.emit()
            self._emit_undo_state()
        return removed

    def add_dax_calculated_column(
        self,
        table_name: str,
        col_name: str,
        expression: str,
    ) -> dict[str, Any]:
        """Compute and attach a DAX calculated column to a Data Model table."""
        self._wb.add_dax_calculated_column(str(table_name), str(col_name), str(expression))
        self._record_undoable_mutation()
        self.data_model_changed.emit()
        self._emit_undo_state()
        return self.get_data_model()

    def evaluate_dax(
        self,
        expression: str,
        *,
        default_table: str | None = None,
        filters: dict[str, Any] | list[tuple[str, str, Any]] | None = None,
        scope_columns: list[tuple[str, str] | str] | None = None,
    ) -> Any:
        """Evaluate an arbitrary DAX expression against the workbook Data Model."""
        return self._wb.evaluate_dax(
            str(expression),
            default_table=default_table,
            filters=filters,
            scope_columns=scope_columns,
        )

    def evaluate_dax_measure(
        self,
        measure_name: str,
        *,
        filters: dict[str, Any] | list[tuple[str, str, Any]] | None = None,
        scope_columns: list[tuple[str, str] | str] | None = None,
    ) -> Any:
        """Evaluate a stored DAX measure under optional filter context."""
        return self._wb.evaluate_dax_measure(
            str(measure_name),
            filters=filters,
            scope_columns=scope_columns,
        )

    def get_data_model(self) -> dict[str, Any]:
        """Return full Data Model schema: tables, columns, relationships, measures."""
        return dict(self._wb.get_data_model())

    def expand_model_fields(self, base_table: str) -> list[tuple[str, str, str]]:
        """Return star-schema expanded fields `(display_field, table, column)` for ``base_table``."""
        return list(self._wb.expand_model_fields(str(base_table)))

    def recalculate_data_model(self) -> int:
        """Re-evaluate all DAX calculated columns across the Data Model (undoable)."""
        updated = int(self._wb.recalculate_data_model())
        self._record_undoable_mutation()
        self.data_model_changed.emit()
        self._emit_undo_state()
        return updated

    def refresh_data_model(self) -> list[str]:
        """Refresh linked Data Model tables in dimension-first order and recalculate DAX columns."""
        dm = self.get_data_model()
        tables = list(dm.get("tables") or [])
        if not tables:
            return []

        rels = list(dm.get("relationships") or [])
        by_low: dict[str, dict[str, Any]] = {str(t["name"]).lower(): t for t in tables}
        deps: dict[str, list[str]] = {str(t["name"]).lower(): [] for t in tables}
        for r in rels:
            if not r.get("active", True):
                continue
            fk = str(r.get("from_table", "")).lower()
            tk = str(r.get("to_table", "")).lower()
            if fk in deps and tk in by_low and tk != fk:
                deps[fk].append(tk)

        order: list[dict[str, Any]] = []
        state: dict[str, int] = {}

        def _visit(k: str) -> None:
            st = state.get(k, 0)
            if st in (1, 2):
                return
            state[k] = 1
            for dk in deps.get(k, []):
                _visit(dk)
            state[k] = 2
            order.append(by_low[k])

        for t in tables:
            _visit(str(t["name"]).lower())

        sheet_map = {s.lower(): s for s in self._wb.sheet_names()}
        excel_tables_by_origin: dict[tuple[str, int, int], dict[str, Any]] = {}
        excel_tables_by_name: dict[str, dict[str, Any]] = {}
        for et in self.list_tables(sheet=None):
            es = str(et.get("sheet", "")).lower()
            rng = et.get("range")
            if rng and len(rng) == 4:
                excel_tables_by_origin[(es, int(rng[0]), int(rng[1]))] = et
            if et.get("name"):
                excel_tables_by_name[str(et["name"]).lower()] = et

        refreshed: list[str] = []
        with self.undo_group("Refresh Data Model"):
            for tbl in order:
                tname = str(tbl["name"])
                src_sheet_raw = tbl.get("source_sheet")
                src_ref = tbl.get("source_ref")
                if not src_sheet_raw or not src_ref:
                    continue
                canon_sheet = sheet_map.get(str(src_sheet_raw).lower())
                if canon_sheet is None:
                    continue
                resolved_ref: tuple[int, int, int, int] | str = str(src_ref)
                matched_et = excel_tables_by_name.get(str(src_ref).strip().lower())
                if matched_et is None:
                    try:
                        (r0, c0), (_r1, _c1) = parse_a1_or_range(str(src_ref))
                        cand_et = excel_tables_by_origin.get((canon_sheet.lower(), r0, c0))
                        if cand_et is not None:
                            matched_et = cand_et
                    except Exception:
                        matched_et = None
                if matched_et is not None and matched_et.get("sheet", "").lower() == canon_sheet.lower():
                    tr0, tc0, tr1, tc1 = (int(x) for x in matched_et["range"])
                    tot_cnt = int(matched_et.get("totals_row_count", 0) or 0)
                    if tot_cnt > 0 and tr1 - tot_cnt >= tr0:
                        tr1 -= tot_cnt
                    resolved_ref = (tr0, tc0, tr1, tc1)
                self.import_sheet_to_data_model(
                    tname,
                    sheet=canon_sheet,
                    range_ref=resolved_ref,
                    has_headers=True,
                )
                refreshed.append(tname)

            self.recalculate_data_model()
        return refreshed

    def refresh_all_data(self, *, progress_cb: Any = None) -> dict[str, Any]:
        """Refresh Power Queries, Data Model, PivotTables/Timelines, and Charts in dependency order."""
        from hms_excel.data_tools.power_query import refresh_all_workbook

        return refresh_all_workbook(self, progress_cb=progress_cb)

    # ------------------------------------------------------------------------
    # VBA Project Inspection/Sandbox & Native XLL Add-Ins
    # ------------------------------------------------------------------------

    def vba_project_info(self) -> dict[str, Any] | None:
        raw = self._wb.vba_project_info()
        return dict(raw) if raw is not None else None

    def list_vba_modules(self) -> list[dict[str, Any]]:
        return [dict(item) for item in self._wb.list_vba_modules()]

    def get_vba_module_source(self, name: str) -> str:
        return str(self._wb.get_vba_module_source(str(name)))

    def set_vba_source_module(
        self,
        name: str,
        kind: str = "Standard",
        source: str = "",
    ) -> None:
        self._wb.set_vba_source_module(str(name), str(kind), str(source))
        self._record_undoable_mutation()
        self.vba_changed.emit()
        self.range_committed.emit(self._active_sheet)
        self.cells_changed.emit(self._active_sheet)
        self._emit_charts_if_present(self._active_sheet)
        self._emit_undo_state()

    def remove_vba_module(self, name: str) -> None:
        self._wb.remove_vba_module(str(name))
        self._record_undoable_mutation()
        self.vba_changed.emit()
        self.range_committed.emit(self._active_sheet)
        self.cells_changed.emit(self._active_sheet)
        self._emit_charts_if_present(self._active_sheet)
        self._emit_undo_state()

    def eval_vba_function(self, name: str, args: list[Any] | None = None) -> Any:
        return self._wb.eval_vba_function(str(name), None if args is None else list(args))

    @property
    def trusted_macros(self) -> bool:
        """Return whether VBA Document Events (``Workbook_Open`` / ``Worksheet_Change`` / ``SelectionChange``) are trusted."""
        return self._trusted_macros

    def set_trusted_macros(self, enabled: bool) -> None:
        flag = bool(enabled)
        if flag != self._trusted_macros:
            self._trusted_macros = flag
            self.trusted_macros_changed.emit(flag)

    def set_vba_userform_spec(self, name: str, spec: dict[str, Any]) -> None:
        """Register or update structured control layout for a VBA ``UserForm``."""
        self._wb.set_vba_userform_spec(str(name), dict(spec))
        self.vba_changed.emit()

    def format_vba_userform_source(self, name: str) -> str:
        """Return full ``VERSION 5.00`` ``.frm`` source text for a VBA ``UserForm`` module."""
        return str(self._wb.format_vba_userform_source(str(name)))

    def _resolve_document_module_for_sheet(self, sheet: str) -> str | None:
        mods = self.list_vba_modules()
        doc_mods = [m for m in mods if str(m.get("kind", "")).lower() == "document"]
        for m in doc_mods:
            if str(m.get("name", "")).lower() == sheet.lower():
                return str(m["name"])
        for m in doc_mods:
            for ak, av in m.get("attributes", []):
                if str(ak).lower() == "vb_name" and str(av).lower() == sheet.lower():
                    return str(m["name"])
        try:
            names = [s.lower() for s in self._wb.sheet_names()]
            idx = names.index(sheet.lower())
            fallback = f"sheet{idx + 1}"
            for m in doc_mods:
                if str(m.get("name", "")).lower() == fallback:
                    return str(m["name"])
        except ValueError:
            pass
        return None

    def _maybe_fire_workbook_open(self) -> None:
        if not self._trusted_macros or self._in_vba_event:
            return
        mods = self.list_vba_modules()
        mod_name = next(
            (
                str(m["name"])
                for m in mods
                if str(m.get("kind", "")).lower() == "document"
                and self._wb.has_vba_module_proc(str(m["name"]), "Workbook_Open")
            ),
            None,
        )
        if mod_name is None:
            return
        self._in_vba_event = True
        try:
            self.run_vba_macro("Workbook_Open", module_name=mod_name, sheet=self._active_sheet)
            self.vba_event_executed.emit(mod_name, "Workbook_Open")
        finally:
            self._in_vba_event = False

    def _maybe_fire_worksheet_event(
        self,
        event_name: str,
        sheet: str,
        target_range: tuple[int, int, int, int],
    ) -> None:
        if not self._trusted_macros or self._in_vba_event or not self._vba_enable_events:
            return
        if self._wb.vba_project_info() is None:
            return
        mod_name = self._resolve_document_module_for_sheet(sheet)
        if mod_name is not None and self._wb.has_vba_module_proc(mod_name, event_name):
            self._in_vba_event = True
            try:
                self.run_vba_macro(
                    event_name,
                    module_name=mod_name,
                    target_sheet=sheet,
                    target_range=target_range,
                    sheet=sheet,
                )
                self.vba_event_executed.emit(mod_name, event_name)
            finally:
                self._in_vba_event = False
        if event_name == "Worksheet_Change" and self._vba_enable_events:
            self._maybe_fire_workbook_sheet_event(
                "Workbook_SheetChange", sheet, target_range=target_range
            )

    def _maybe_fire_worksheet_simple_event(
        self,
        event_name: str,
        sheet: str,
    ) -> None:
        if not self._trusted_macros or self._in_vba_event or not self._vba_enable_events:
            return
        if self._wb.vba_project_info() is None:
            return
        canon = self._find_canonical_sheet(sheet) or sheet
        mod_name = self._resolve_document_module_for_sheet(canon)
        if mod_name is None or not self._wb.has_vba_module_proc(mod_name, event_name):
            return
        self._in_vba_event = True
        try:
            self.run_vba_macro(
                event_name,
                module_name=mod_name,
                sheet=canon,
            )
            self.vba_event_executed.emit(mod_name, event_name)
        finally:
            self._in_vba_event = False

    def _resolve_workbook_document_module(self, proc_name: str) -> str | None:
        if self._wb.vba_project_info() is None:
            return None
        doc_mods = [
            m
            for m in self.list_vba_modules()
            if str(m.get("kind", "")).lower() == "document"
        ]
        for m in doc_mods:
            name = str(m["name"])
            if name.lower() == "thisworkbook" and self._wb.has_vba_module_proc(
                name, proc_name
            ):
                return name
        for m in doc_mods:
            name = str(m["name"])
            if self._wb.has_vba_module_proc(name, proc_name):
                return name
        return None

    def _maybe_fire_workbook_sheet_event(
        self,
        event_name: str,
        sheet: str,
        *,
        target_range: tuple[int, int, int, int] | None = None,
    ) -> None:
        if not self._trusted_macros or self._in_vba_event or not self._vba_enable_events:
            return
        mod_name = self._resolve_workbook_document_module(event_name)
        if mod_name is None:
            return
        canon = self._find_canonical_sheet(sheet) or sheet
        self._in_vba_event = True
        try:
            self.run_vba_macro(
                event_name,
                module_name=mod_name,
                sheet=self._active_sheet,
                sheet_arg=canon,
                target_sheet=canon if target_range is not None else None,
                target_range=target_range,
            )
            self.vba_event_executed.emit(mod_name, event_name)
        finally:
            self._in_vba_event = False

    def _is_save_as_target(self, target: str) -> bool:
        if not self._current_file_path:
            return True
        try:
            return Path(target).resolve() != Path(self._current_file_path).resolve()
        except OSError:
            return str(target) != self._current_file_path

    def _check_before_save(self, target: str) -> None:
        if not self.fire_workbook_before_save(self._is_save_as_target(target)):
            raise VbaEventCancelledError("Save cancelled by Workbook_BeforeSave event")

    def fire_workbook_before_save(self, save_as_ui: bool = False) -> bool:
        """Fire ``ThisWorkbook.Workbook_BeforeSave(SaveAsUI, Cancel)``; return False if cancelled."""
        if not self._trusted_macros or self._in_vba_event or not self._vba_enable_events:
            return True
        mod_name = self._resolve_workbook_document_module("Workbook_BeforeSave")
        if mod_name is None:
            return True
        self._in_vba_event = True
        try:
            res = self.run_vba_macro(
                "Workbook_BeforeSave",
                args=[bool(save_as_ui), False],
                module_name=mod_name,
                sheet=self._active_sheet,
            )
            self.vba_event_executed.emit(mod_name, "Workbook_BeforeSave")
            out_args = res.get("args") or []
            if len(out_args) >= 2:
                cancelled = bool(out_args[1])
            else:
                cancelled = bool(res.get("cancelled", False))
            return not cancelled
        finally:
            self._in_vba_event = False

    def fire_workbook_before_close(self) -> bool:
        """Fire ``ThisWorkbook.Workbook_BeforeClose(Cancel)``; return False if cancelled."""
        if not self._trusted_macros or self._in_vba_event or not self._vba_enable_events:
            return True
        mod_name = self._resolve_workbook_document_module("Workbook_BeforeClose")
        if mod_name is None:
            return True
        self._in_vba_event = True
        try:
            res = self.run_vba_macro(
                "Workbook_BeforeClose",
                args=[False],
                module_name=mod_name,
                sheet=self._active_sheet,
            )
            self.vba_event_executed.emit(mod_name, "Workbook_BeforeClose")
            out_args = res.get("args") or []
            if len(out_args) >= 1:
                cancelled = bool(out_args[0])
            else:
                cancelled = bool(res.get("cancelled", False))
            return not cancelled
        finally:
            self._in_vba_event = False

    def _fire_worksheet_cancellable_event(
        self,
        event_name: str,
        sheet: str,
        target_range: tuple[int, int, int, int],
    ) -> bool:
        if not self._trusted_macros or self._in_vba_event or not self._vba_enable_events:
            return False
        if self._wb.vba_project_info() is None:
            return False
        canon = self._find_canonical_sheet(sheet) or sheet
        mod_name = self._resolve_document_module_for_sheet(canon)
        if mod_name is None or not self._wb.has_vba_module_proc(mod_name, event_name):
            return False
        self._in_vba_event = True
        try:
            res = self.run_vba_macro(
                event_name,
                args=[False],
                module_name=mod_name,
                target_sheet=canon,
                target_range=target_range,
                sheet=canon,
            )
            self.vba_event_executed.emit(mod_name, event_name)
            cancelled = bool(res.get("cancelled", False))
            if not cancelled:
                out_args = res.get("args") or []
                if len(out_args) >= 2:
                    cancelled = bool(out_args[1])
            return cancelled
        finally:
            self._in_vba_event = False

    def fire_worksheet_before_double_click(
        self, sheet: str | None = None, row: int = 0, col: int = 0
    ) -> bool:
        """Fire ``Worksheet_BeforeDoubleClick(Target, Cancel)``; return True if cancelled."""
        target = sheet if sheet is not None else self._active_sheet
        r, c = int(row), int(col)
        return self._fire_worksheet_cancellable_event(
            "Worksheet_BeforeDoubleClick", target, (r, c, r, c)
        )

    def fire_worksheet_before_right_click(
        self, sheet: str | None = None, row: int = 0, col: int = 0
    ) -> bool:
        """Fire ``Worksheet_BeforeRightClick(Target, Cancel)``; return True if cancelled."""
        target = sheet if sheet is not None else self._active_sheet
        r, c = int(row), int(col)
        return self._fire_worksheet_cancellable_event(
            "Worksheet_BeforeRightClick", target, (r, c, r, c)
        )

    def selection_reference_a1(self, *, include_sheet: bool = False) -> str:
        """Return active selection formatted in Excel A1 notation (for UserForm ``RefEdit``)."""
        r0, c0, r1, c1 = self._selection_ranges[-1] if self._selection_ranges else (0, 0, 0, 0)
        tl = coord_to_a1(min(r0, r1), min(c0, c1))
        br = coord_to_a1(max(r0, r1), max(c0, c1))
        a1 = tl if tl == br else f"{tl}:{br}"
        if include_sheet:
            return f"{quote_sheet_name(self._active_sheet)}!{a1}"
        return a1

    def set_vba_input_box_handler(
        self, handler: Callable[[str, str, str], str | None] | None
    ) -> None:
        """Register or clear the interactive callback for VBA ``InputBox(...)``."""
        self._vba_input_box_handler = handler

    def run_vba_macro(
        self,
        proc_name: str,
        args: list[Any] | None = None,
        *,
        sheet: str | None = None,
        module_name: str | None = None,
        target_sheet: str | None = None,
        target_range: tuple[int, int, int, int] | None = None,
        form_controls: dict[str, str] | None = None,
        form_control_meta: dict[str, Any] | None = None,
        sheet_arg: str | None = None,
        input_box_callback: Any | None = None,
        trusted_external_com: bool = False,
        fso_allowed_roots: list[str] | None = None,
        external_com_handler: Any | None = None,
    ) -> dict[str, Any]:
        """Run a sandboxed VBA `Sub` or `Function` macro with atomic Undo/Redo."""
        eff_sheet = sheet if sheet is not None else self._active_sheet
        eff_cb = (
            input_box_callback
            if input_box_callback is not None
            else self._vba_input_box_handler
        )
        res = dict(
            self._wb.run_vba_macro(
                str(proc_name),
                None if args is None else list(args),
                active_sheet=eff_sheet,
                module_name=module_name,
                target_sheet=target_sheet,
                target_range=target_range,
                form_controls=form_controls,
                form_control_meta=form_control_meta,
                sheet_arg=sheet_arg,
                input_box_callback=eff_cb,
                trusted_external_com=bool(trusted_external_com),
                fso_allowed_roots=(
                    None if fso_allowed_roots is None else [str(p) for p in fso_allowed_roots]
                ),
                external_com_handler=external_com_handler,
            )
        )
        if "enable_events" in res:
            self._vba_enable_events = bool(res["enable_events"])
        if res.get("changed_cells"):
            self._set_dirty(True)
        self.undo_state_changed.emit(self.can_undo(), self.can_redo())
        for sh in self._wb.sheet_names():
            self.range_committed.emit(sh)
            self.cells_changed.emit(sh)
            self._emit_charts_if_present(sh)
        return res

    def vba_debug_start(
        self,
        proc_name: str,
        *,
        module_name: str | None = None,
        args: list[Any] | None = None,
        active_sheet: str | None = None,
        breakpoints: list[tuple[str, int]] | None = None,
        input_box_callback: Any | None = None,
        pause_on_entry: bool = True,
    ) -> dict[str, Any]:
        """Start a resumable step-debugger session for a VBA procedure."""
        eff_sheet = active_sheet if active_sheet is not None else self._active_sheet
        eff_cb = (
            input_box_callback
            if input_box_callback is not None
            else self._vba_input_box_handler
        )
        return dict(
            self._wb.vba_debug_start(
                str(proc_name),
                module_name=module_name,
                args=None if args is None else list(args),
                active_sheet=eff_sheet,
                breakpoints=None if breakpoints is None else [(str(m), int(l)) for m, l in breakpoints],
                input_box_callback=eff_cb,
                pause_on_entry=bool(pause_on_entry),
            )
        )

    def vba_debug_set_breakpoints(self, breakpoints: list[tuple[str, int]]) -> None:
        self._wb.vba_debug_set_breakpoints([(str(m), int(l)) for m, l in breakpoints])

    def vba_debug_step_into(self) -> dict[str, Any]:
        return dict(self._wb.vba_debug_step_into())

    def vba_debug_step_over(self) -> dict[str, Any]:
        return dict(self._wb.vba_debug_step_over())

    def vba_debug_step_out(self) -> dict[str, Any]:
        return dict(self._wb.vba_debug_step_out())

    def vba_debug_continue(self) -> dict[str, Any]:
        return dict(self._wb.vba_debug_continue())

    def vba_debug_snapshot(self) -> dict[str, Any]:
        return dict(self._wb.vba_debug_snapshot())

    def vba_debug_eval_immediate(self, snippet: str) -> str:
        return str(self._wb.vba_debug_eval_immediate(str(snippet)))

    def vba_debug_eval_watches(self, exprs: list[str]) -> list[dict[str, Any]]:
        return [dict(item) for item in self._wb.vba_debug_eval_watches([str(e) for e in exprs])]

    def vba_debug_commit(self) -> dict[str, Any]:
        """Atomically commit buffered edits from a finished VBA debug session."""
        res = dict(self._wb.vba_debug_commit())
        if "enable_events" in res:
            self._vba_enable_events = bool(res["enable_events"])
        if res.get("changed_cells"):
            self._set_dirty(True)
            self.undo_state_changed.emit(self.can_undo(), self.can_redo())
            for sh in self._wb.sheet_names():
                self.range_committed.emit(sh)
                self.cells_changed.emit(sh)
                self._emit_charts_if_present(sh)
        return res

    def vba_debug_stop(self) -> None:
        self._wb.vba_debug_stop()

    def load_xll_addin(self, path: str | Path) -> dict[str, Any]:
        info = dict(self._wb.load_xll_addin(str(path)))
        self.xll_addins_changed.emit()
        self.range_committed.emit(self._active_sheet)
        self.cells_changed.emit(self._active_sheet)
        self._emit_charts_if_present(self._active_sheet)
        return info

    def unload_xll_addin(self, path_or_name: str) -> None:
        self._wb.unload_xll_addin(str(path_or_name))
        self.xll_addins_changed.emit()
        self.range_committed.emit(self._active_sheet)
        self.cells_changed.emit(self._active_sheet)
        self._emit_charts_if_present(self._active_sheet)

    def list_xll_addins(self) -> list[dict[str, Any]]:
        return [dict(item) for item in self._wb.list_xll_addins()]

    # ------------------------------------------------------------------
    # Phase 10E: Threaded Comments, Track Changes, Ink & Inspector
    # ------------------------------------------------------------------

    def list_persons(self) -> list[dict[str, Any]]:
        return [dict(p) for p in self._wb.list_persons()]

    def ensure_person(
        self,
        display_name: str,
        *,
        user_id: str | None = None,
        provider_id: str | None = None,
    ) -> dict[str, Any]:
        return dict(
            self._wb.ensure_person(
                str(display_name), user_id=user_id, provider_id=provider_id
            )
        )

    def add_threaded_comment(
        self,
        row: int,
        col: int,
        text: str,
        *,
        author: str = "User",
        parent_id: str | None = None,
        d_t: str | None = None,
        sheet: str | None = None,
    ) -> str:
        target_sheet = sheet if sheet is not None else self._active_sheet
        cid = str(
            self._wb.add_threaded_comment(
                target_sheet,
                int(row),
                int(col),
                str(text),
                author=str(author),
                parent_id=parent_id,
                d_t=d_t,
            )
        )
        self._emit_comment_mutation(target_sheet)
        return cid

    def list_threaded_comments(self, sheet: str | None = None) -> list[dict[str, Any]]:
        return [dict(item) for item in self._wb.list_threaded_comments(sheet=sheet)]

    def resolve_threaded_comment(
        self,
        comment_id: str,
        done: bool = True,
        *,
        sheet: str | None = None,
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.resolve_threaded_comment(target_sheet, str(comment_id), bool(done))
        self._emit_comment_mutation(target_sheet)

    def delete_threaded_comment(
        self,
        comment_id: str,
        *,
        sheet: str | None = None,
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.delete_threaded_comment(target_sheet, str(comment_id))
        self._emit_comment_mutation(target_sheet)

    def is_change_tracking_enabled(self) -> bool:
        return bool(self._wb.is_change_tracking_enabled())

    def change_tracking_author(self) -> str:
        return str(self._wb.change_tracking_author())

    def set_change_tracking_enabled(
        self, enabled: bool, *, author: str | None = None
    ) -> None:
        self._wb.set_change_tracking_enabled(bool(enabled), author=author)
        self.track_changes_changed.emit()

    def list_change_log(self) -> list[dict[str, Any]]:
        return [dict(item) for item in self._wb.list_change_log()]

    def accept_change(self, change_id: int) -> None:
        self._wb.accept_change(int(change_id))
        self._record_undoable_mutation()
        self.track_changes_changed.emit()
        self._emit_undo_state()

    def reject_change(self, change_id: int) -> None:
        self._wb.reject_change(int(change_id))
        self._record_undoable_mutation()
        self.track_changes_changed.emit()
        for sh in self._wb.sheet_names():
            self.range_committed.emit(sh)
            self.cells_changed.emit(sh)
            self._emit_charts_if_present(sh)
        self._emit_undo_state()

    def accept_all_changes(self) -> None:
        self._wb.accept_all_changes()
        self._record_undoable_mutation()
        self.track_changes_changed.emit()
        self._emit_undo_state()

    def reject_all_changes(self) -> None:
        self._wb.reject_all_changes()
        self._record_undoable_mutation()
        self.track_changes_changed.emit()
        for sh in self._wb.sheet_names():
            self.range_committed.emit(sh)
            self.cells_changed.emit(sh)
            self._emit_charts_if_present(sh)
        self._emit_undo_state()

    def add_ink_stroke(
        self,
        points: list[tuple[float, float]],
        *,
        pen_kind: str = "pen",
        color_rgb: int = 0x1F1F1F,
        width_px: float = 2.5,
        opacity: float = 1.0,
        sheet: str | None = None,
    ) -> int:
        target_sheet = sheet if sheet is not None else self._active_sheet
        sid = int(
            self._wb.add_ink_stroke(
                target_sheet,
                [(float(x), float(y)) for x, y in points],
                pen_kind=str(pen_kind),
                color_rgb=int(color_rgb) & 0xFFFFFF,
                width_px=float(width_px),
                opacity=float(opacity),
            )
        )
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.ink_changed.emit(canonical)
        self._emit_undo_state()
        return sid

    def list_ink_strokes(self, sheet: str | None = None) -> list[dict[str, Any]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return [dict(item) for item in self._wb.list_ink_strokes(target_sheet)]

    def remove_ink_stroke(self, stroke_id: int, *, sheet: str | None = None) -> bool:
        target_sheet = sheet if sheet is not None else self._active_sheet
        removed = bool(self._wb.remove_ink_stroke(target_sheet, int(stroke_id)))
        if removed:
            canonical = self._find_canonical_sheet(target_sheet) or target_sheet
            self._record_undoable_mutation()
            self.ink_changed.emit(canonical)
            self._emit_undo_state()
        return removed

    def clear_ink_strokes(self, sheet: str | None = None) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.clear_ink_strokes(target_sheet)
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.ink_changed.emit(canonical)
        self._emit_undo_state()

    def inspect_document(self) -> dict[str, Any]:
        return dict(self._wb.inspect_document())

    def scrub_document(self, categories: list[str]) -> dict[str, int]:
        res = {k: int(v) for k, v in dict(self._wb.scrub_document(list(categories))).items()}
        self._record_undoable_mutation()
        for sh in self._wb.sheet_names():
            self.comments_changed.emit(sh)
            self.ink_changed.emit(sh)
            self.dimensions_changed.emit(sh)
        self.sheets_modified.emit()
        self.track_changes_changed.emit()
        self._emit_undo_state()
        return res

    def get_cell_raw_input(
        self, row: int, col: int, *, sheet: str | None = None
    ) -> str | None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return self._wb.get_cell_raw_input(target_sheet, int(row), int(col))

    def list_ooxml_parts(self) -> list[str]:
        return list(self._wb.list_custom_parts())

    def upsert_root_relationship(self, rel_type: str, target_part: str) -> None:
        self._wb.upsert_root_relationship(str(rel_type), str(target_part))

    # ---- Phase 12B: What-If Analysis, Consolidate, Forecast Sheet, External Links ----

    def set_data_table(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        *,
        row_input: tuple[int, int] | None = None,
        col_input: tuple[int, int] | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        ri = None if row_input is None else (int(row_input[0]), int(row_input[1]))
        ci = None if col_input is None else (int(col_input[0]), int(col_input[1]))
        spec = dict(
            self._wb.set_data_table(
                target_sheet, int(r0), int(c0), int(r1), int(c1), ri, ci
            )
        )
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.cells_changed.emit(canonical)
        self.range_committed.emit(canonical)
        self.dimensions_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()
        return spec

    def get_data_tables(self, sheet: str | None = None) -> list[dict[str, Any]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return [dict(item) for item in self._wb.get_data_tables(target_sheet)]

    def save_scenario(
        self,
        name: str,
        changing_cells: list[tuple[int, int, Any]],
        *,
        comment: str = "",
        user: str = "",
        locked: bool = True,
        hidden: bool = False,
        sheet: str | None = None,
    ) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        norm_cells = [(int(r), int(c), val) for r, c, val in changing_cells]
        self._wb.save_scenario(
            target_sheet,
            str(name),
            norm_cells,
            str(comment),
            str(user),
            bool(locked),
            bool(hidden),
        )
        self._record_undoable_mutation()
        self._emit_undo_state()

    def delete_scenario(self, name: str, *, sheet: str | None = None) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.delete_scenario(target_sheet, str(name))
        self._record_undoable_mutation()
        self._emit_undo_state()

    def show_scenario(self, name: str, *, sheet: str | None = None) -> None:
        target_sheet = sheet if sheet is not None else self._active_sheet
        self._wb.show_scenario(target_sheet, str(name))
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.cells_changed.emit(canonical)
        self.range_committed.emit(canonical)
        self.dimensions_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()

    def get_scenarios(self, sheet: str | None = None) -> list[dict[str, Any]]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        return [dict(item) for item in self._wb.get_scenarios(target_sheet)]

    def create_scenario_summary_sheet(
        self,
        result_cells: list[tuple[int, int]] | None = None,
        *,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        target_sheet = sheet if sheet is not None else self._active_sheet
        res_coords = [
            (int(r), int(c)) for r, c in (result_cells or [])
        ]
        summary = dict(
            self._wb.create_scenario_summary_sheet(target_sheet, res_coords)
        )
        new_sheet = str(summary["sheet_name"])
        self._record_undoable_mutation()
        self.sheets_modified.emit()
        self.set_active_sheet(new_sheet)
        self.dimensions_changed.emit(new_sheet)
        self.cells_changed.emit(new_sheet)
        self.style_changed.emit(new_sheet)
        self._emit_undo_state()
        return summary

    def consolidate_ranges(
        self,
        dest_r0: int,
        dest_c0: int,
        sources: list[tuple[str, int, int, int, int]],
        *,
        function: str | int = "sum",
        use_top_row: bool = True,
        use_left_col: bool = True,
        create_links: bool = False,
        dest_sheet: str | None = None,
    ) -> dict[str, Any]:
        target_sheet = dest_sheet if dest_sheet is not None else self._active_sheet
        norm_sources = [
            (str(sh), int(r0), int(c0), int(r1), int(c1))
            for sh, r0, c0, r1, c1 in sources
        ]
        res = dict(
            self._wb.consolidate_ranges(
                target_sheet,
                int(dest_r0),
                int(dest_c0),
                norm_sources,
                function=function,
                use_top_row=bool(use_top_row),
                use_left_col=bool(use_left_col),
                create_links=bool(create_links),
            )
        )
        canonical = self._find_canonical_sheet(target_sheet) or target_sheet
        self._record_undoable_mutation()
        self.cells_changed.emit(canonical)
        self.range_committed.emit(canonical)
        self.dimensions_changed.emit(canonical)
        self.outline_changed.emit(canonical)
        self._emit_charts_if_present(canonical)
        self._emit_undo_state()
        return res

    def create_forecast_sheet(
        self,
        timeline_range: str,
        values_range: str,
        forecast_end: float | int | str,
        *,
        source_sheet: str | None = None,
        confidence_level: float = 0.95,
        seasonality: int = 1,
        data_completion: int = 1,
        aggregation: int = 1,
        include_chart: bool = True,
    ) -> dict[str, Any]:
        from hms_excel.data_tools.forecast_sheet import create_forecast_sheet

        return create_forecast_sheet(
            self,
            timeline_range,
            values_range,
            forecast_end,
            source_sheet=source_sheet,
            confidence_level=confidence_level,
            seasonality=seasonality,
            data_completion=data_completion,
            aggregation=aggregation,
            include_chart=include_chart,
        )

    def list_external_links(self) -> list[dict[str, Any]]:
        return [dict(item) for item in self._wb.list_external_links()]

    def set_external_link_cache(
        self,
        name: str,
        *,
        target: str = "",
        sheet_names: list[str] | None = None,
        cached_cells: dict[str, dict[Any, Any]] | None = None,
    ) -> None:
        self._wb.set_external_link_cache(
            str(name),
            str(target),
            list(sheet_names or []),
            cached_cells,
        )
        self._record_non_undoable_mutation()
        for sh in self._wb.sheet_names():
            self.range_committed.emit(sh)
            self.cells_changed.emit(sh)
            self._emit_charts_if_present(sh)

    def update_external_link(
        self,
        book_name: str,
        file_path: str | None = None,
    ) -> int:
        updated = int(self._wb.update_external_link(str(book_name), file_path))
        self._record_non_undoable_mutation()
        for sh in self._wb.sheet_names():
            self.range_committed.emit(sh)
            self.cells_changed.emit(sh)
            self._emit_charts_if_present(sh)
        return updated

    def break_external_link(self, book_name: str) -> int:
        replaced = int(self._wb.break_external_link(str(book_name)))
        self._record_undoable_mutation()
        for sh in self._wb.sheet_names():
            self.range_committed.emit(sh)
            self.cells_changed.emit(sh)
            self._emit_charts_if_present(sh)
        self._emit_undo_state()
        return replaced


_READ_ONLY_MUTATOR_METHODS: tuple[str, ...] = (
    "add_sheet",
    "rename_sheet",
    "delete_sheet",
    "move_sheet",
    "duplicate_sheet",
    "set_tab_color",
    "set_sheet_visibility",
    "set_cell_input",
    "set_cell_input_r1c1",
    "set_range_inputs",
    "set_cells_bulk",
    "apply_style_range",
    "apply_style_ranges",
    "clear_ranges",
    "apply_border_preset",
    "merge_cells",
    "unmerge_cells",
    "merge_ranges_mode",
    "apply_rich_paste",
    "set_col_width",
    "set_row_height",
    "set_col_widths_range",
    "set_row_heights_range",
    "set_row_hidden",
    "set_col_hidden",
    "set_rows_hidden_range",
    "set_cols_hidden_range",
    "shift_cells",
    "set_array_formula",
    "insert_rows",
    "delete_rows",
    "insert_cols",
    "delete_cols",
    "replace_one",
    "replace_all",
    "set_calc_mode",
    "set_r1c1_mode",
    "set_date_1904",
    "set_iterate",
    "set_iterate_count",
    "set_iterate_delta",
    "set_freeze_panes",
    "set_split_panes",
    "set_window_view",
    "set_right_to_left",
    "set_view_mode",
    "set_show_gridlines",
    "set_show_headings",
    "set_defined_name",
    "delete_defined_name",
    "undo",
    "redo",
    "set_custom_part",
    "remove_custom_part",
    "upsert_root_relationship",
    "text_to_columns",
    "create_table",
    "delete_table",
    "update_table",
    "resize_table",
    "set_table_column_total",
    "toggle_auto_filter",
    "apply_column_filter",
    "clear_column_filter",
    "clear_auto_filter",
    "reapply_auto_filter",
    "sort_range",
    "add_cf_rule",
    "update_cf_rule",
    "delete_cf_rule",
    "reorder_cf_rules",
    "clear_cf_rules",
    "set_validation",
    "delete_validation",
    "remove_duplicates",
    "flash_fill",
    "goal_seek",
    "group_rows",
    "ungroup_rows",
    "group_cols",
    "ungroup_cols",
    "toggle_row_outline_group",
    "toggle_col_outline_group",
    "show_outline_level",
    "set_col_outline",
    "insert_subtotal_groups",
    "add_shape",
    "add_picture",
    "add_camera_picture",
    "update_drawing",
    "update_camera_picture_range",
    "reorder_drawing",
    "add_form_control",
    "update_form_control",
    "activate_form_control",
    "click_form_control",
    "delete_drawing",
    "set_comment",
    "delete_comment",
    "ensure_person",
    "add_threaded_comment",
    "resolve_threaded_comment",
    "delete_threaded_comment",
    "set_cell_hyperlink",
    "remove_cell_hyperlink",
    "apply_cell_hyperlink_edit",
    "create_chart",
    "create_chart_from_selection",
    "update_chart",
    "delete_chart",
    "create_pivot_table",
    "update_pivot_table",
    "refresh_pivot_table",
    "refresh_pivot_cache",
    "delete_pivot_table",
    "create_pivot_slicer",
    "toggle_slicer_selection",
    "set_slicer_selection",
    "clear_slicer_filter",
    "delete_pivot_slicer",
    "update_pivot_slicer",
    "create_pivot_timeline",
    "set_timeline_selection",
    "clear_timeline_filter",
    "delete_pivot_timeline",
    "update_pivot_timeline",
    "set_pivot_item_detail",
    "drill_down_pivot_cell",
    "create_sparkline_group",
    "update_sparkline_group",
    "delete_sparkline_group",
    "set_page_setup",
    "set_print_area",
    "set_print_titles",
    "set_manual_page_break",
    "reset_all_page_breaks",
    "save_custom_view",
    "show_custom_view",
    "delete_custom_view",
    "set_encryption_password",
    "set_cell_protection",
    "protect_sheet",
    "unprotect_sheet",
    "set_protected_ranges",
    "unlock_protected_range",
    "protect_workbook",
    "unprotect_workbook",
    "set_file_sharing",
    "clear_file_sharing",
    "import_sheet_to_data_model",
    "add_data_model_table",
    "remove_data_model_table",
    "add_model_relationship",
    "remove_model_relationship",
    "set_dax_measure",
    "remove_dax_measure",
    "add_dax_calculated_column",
    "recalculate_data_model",
    "refresh_data_model",
    "refresh_all_data",
    "set_vba_source_module",
    "remove_vba_module",
    "set_vba_userform_spec",
    "run_vba_macro",
    "vba_debug_commit",
    "set_change_tracking_enabled",
    "accept_change",
    "reject_change",
    "accept_all_changes",
    "reject_all_changes",
    "add_ink_stroke",
    "remove_ink_stroke",
    "clear_ink_strokes",
    "scrub_document",
    "set_data_table",
    "save_scenario",
    "delete_scenario",
    "show_scenario",
    "create_scenario_summary_sheet",
    "consolidate_ranges",
    "create_forecast_sheet",
    "set_external_link_cache",
    "update_external_link",
    "break_external_link",
)


def _install_read_only_mutator_guards() -> None:
    for meth_name in _READ_ONLY_MUTATOR_METHODS:
        orig = getattr(WorkbookBridge, meth_name, None)
        if orig is None or getattr(orig, "_read_only_guarded", False):
            continue

        @functools.wraps(orig)
        def _guarded(self: WorkbookBridge, *args: Any, __orig: Any = orig, **kwargs: Any) -> Any:
            self._ensure_writable()
            return __orig(self, *args, **kwargs)

        _guarded._read_only_guarded = True  # type: ignore[attr-defined]
        setattr(WorkbookBridge, meth_name, _guarded)


_install_read_only_mutator_guards()

# What the user does to cells happens on every sheet chosen on the tabs, as in Excel. A call that
# names its sheet changes that sheet alone.
_GROUP_EDIT_METHODS: tuple[str, ...] = (
    "set_cell_input",
    "set_cell_input_r1c1",
    "enter_user_texts",
    "set_range_inputs",
    "apply_style_range",
    "apply_style_ranges",
    "set_rich_texts",
    "set_array_formula",
    "clear_ranges",
    "merge_cells",
    "unmerge_cells",
    "set_col_width",
    "set_row_height",
    "set_col_widths_range",
    "set_row_heights_range",
    "set_rows_hidden_range",
    "set_cols_hidden_range",
    "insert_rows",
    "delete_rows",
    "insert_cols",
    "delete_cols",
    "shift_cells",
    "set_page_setup",
    "apply_rich_paste",
)


def _install_group_edits() -> None:
    for meth_name in _GROUP_EDIT_METHODS:
        orig = getattr(WorkbookBridge, meth_name)

        @functools.wraps(orig)
        def _grouped(self: WorkbookBridge, *args: Any, __orig: Any = orig, **kwargs: Any) -> Any:
            name = __orig.__name__
            where = "dst_sheet" if name == "apply_rich_paste" else "sheet"
            if (
                not self._sheet_group
                or self._in_group_edit
                or kwargs.get(where) is not None
                or (where == "dst_sheet" and args and args[0].get("mode") == "cut")
                or (args and isinstance(args[0], str) and name in _SHEET_FIRST)
                or len(sheets := self.selected_sheets()) < 2
            ):
                return __orig(self, *args, **kwargs)
            kwargs.pop(where, None)
            active = self._active_sheet
            result = None
            calls = dict.fromkeys(sheets, args)
            if name == "set_page_setup" and isinstance(args[0], dict):
                # Only what the user changed goes to the other sheets.
                now = self.get_page_setup()
                changed = {k: v for k, v in args[0].items() if k not in now or now[k] != v}
                calls = {s: (args[0] if s == active else changed,) for s in sheets}
            self._in_group_edit = True
            try:
                with self.undo_group("Edit Sheets"):
                    for target, call_args in calls.items():
                        done = __orig(self, *call_args, **{where: target}, **kwargs)
                        if target == active:
                            result = done
            finally:
                self._in_group_edit = False
            return result

        setattr(WorkbookBridge, meth_name, _grouped)


#: Methods that also take the sheet as their first argument.
_SHEET_FIRST = frozenset({"set_cell_input", "set_cell_input_r1c1", "set_col_width", "set_row_height"})

_install_group_edits()


