"""COM-style 1-based ``Range`` implementation for HMS-ECELL automation."""

from __future__ import annotations

import datetime as dt
import math
from typing import TYPE_CHECKING, Any
import weakref

import hms_excel_core

from ._helpers import (
    MAX_COLS,
    MAX_ROWS,
    a1_to_r1c1,
    cell_value_to_com,
    coerce_color_to_rgb,
    col_to_letters,
    format_range_a1,
    format_sheet_prefix,
    parse_a1_ref,
    py_value_to_cell_input,
    r1c1_to_a1,
)
from .enums import (
    XlBordersIndex,
    XlCellType,
    XlConstants,
    XlDirection,
    XlFindLookIn,
    XlHAlign,
    XlLookAt,
    XlPasteSpecialOperation,
    XlPasteType,
    XlSearchDirection,
    XlSearchOrder,
    XlVAlign,
)
from .objects import (
    _HALIGN_NAME_TO_CODE,
    _VALIGN_NAME_TO_CODE,
    Borders,
    DisplayFormatObj,
    Font,
    FormatConditions,
    Interior,
    SparklineGroups,
    Validation,
)

if TYPE_CHECKING:
    from hms_excel.bridge import WorkbookBridge

_MAX_MATERIALIZED_CELLS = 262_144


def _parse_crit(raw: Any) -> dict[str, str]:
    s = "" if raw is None else str(raw).strip()
    for prefix, op in (
        (">=", "greater_equal"),
        ("<=", "less_equal"),
        ("<>", "not_equals"),
        ("!=", "not_equals"),
        (">", "greater"),
        ("<", "less"),
        ("=", "equals"),
    ):
        if s.startswith(prefix):
            return {"op": op, "val": s[len(prefix) :]}
    return {"op": "equals", "val": s}


def _build_com_filter_rule(
    criteria1: Any,
    operator: Any,
    criteria2: Any,
) -> dict[str, Any]:
    op_code = int(operator) if operator is not None and not isinstance(operator, str) else 7
    if isinstance(criteria1, (list, tuple)):
        vals = ["" if v is None else str(v) for v in criteria1]
        return {
            "type": "values",
            "values": [v for v in vals if v != ""],
            "include_blank": "" in vals,
            "date_groups": [],
        }
    if op_code == 11:
        return {
            "type": "dynamic",
            "criteria": int(criteria1) if isinstance(criteria1, int) else str(criteria1),
        }
    if op_code in (8, 9):
        rgb = coerce_color_to_rgb(criteria1)
        return {
            "type": "color",
            "target_rgb": rgb,
            "is_font": op_code == 9,
        }
    if op_code in (12, 13):
        return {
            "type": "color",
            "target_rgb": None,
            "is_font": op_code == 13,
        }
    if op_code in (1, 2) and criteria2 is not None:
        return {
            "type": "custom",
            "criteria": [_parse_crit(criteria1), _parse_crit(criteria2)],
            "and_mode": op_code == 1,
        }
    if op_code in (3, 4, 5, 6):
        val = 10.0 if criteria1 is None else float(criteria1)
        return {
            "type": "top10",
            "top": op_code in (3, 5),
            "percent": op_code in (5, 6),
            "val": val,
        }
    s1 = "" if criteria1 is None else str(criteria1)
    if s1.startswith((">=", "<=", "<>", "!=", ">", "<")):
        return {
            "type": "custom",
            "criteria": [_parse_crit(s1)],
            "and_mode": True,
        }
    if s1.startswith("="):
        v = s1[1:]
        return {
            "type": "values",
            "values": [] if v == "" else [v],
            "include_blank": v == "",
            "date_groups": [],
        }
    return {
        "type": "values",
        "values": [] if s1 == "" else [s1],
        "include_blank": s1 == "",
        "date_groups": [],
    }


def _extract_2d_or_scalar_patch(
    value: Any, nrows: int, ncols: int, *, date_1904: bool
) -> tuple[list[tuple[int, int, str]], list[tuple[int, int, str]]]:
    """Return ``(cell_edits, date_fmt_cells)`` offsets ``(dr, dc, payload)``."""
    edits: list[tuple[int, int, str]] = []
    date_fmts: list[tuple[int, int, str]] = []

    is_seq = isinstance(value, (list, tuple))
    if not is_seq:
        raw, fmt = py_value_to_cell_input(value, date_1904=date_1904)
        for dr in range(nrows):
            for dc in range(ncols):
                edits.append((dr, dc, raw))
                if fmt:
                    date_fmts.append((dr, dc, fmt))
        return edits, date_fmts

    seq = list(value)
    if not seq:
        return edits, date_fmts

    is_2d = any(isinstance(row, (list, tuple)) for row in seq)
    if is_2d:
        for dr in range(nrows):
            row_seq = list(seq[dr]) if dr < len(seq) and isinstance(seq[dr], (list, tuple)) else []
            for dc in range(ncols):
                cell_val = row_seq[dc] if dc < len(row_seq) else None
                raw, fmt = py_value_to_cell_input(cell_val, date_1904=date_1904)
                edits.append((dr, dc, raw))
                if fmt:
                    date_fmts.append((dr, dc, fmt))
        return edits, date_fmts

    # 1D sequence: map horizontally when ncols > 1 or nrows == 1, vertically when single column.
    if ncols == 1 and nrows > 1:
        for dr in range(nrows):
            cell_val = seq[dr] if dr < len(seq) else None
            raw, fmt = py_value_to_cell_input(cell_val, date_1904=date_1904)
            edits.append((dr, 0, raw))
            if fmt:
                date_fmts.append((dr, 0, fmt))
    else:
        for dr in range(nrows):
            for dc in range(ncols):
                cell_val = seq[dc] if dc < len(seq) else None
                raw, fmt = py_value_to_cell_input(cell_val, date_1904=date_1904)
                edits.append((dr, dc, raw))
                if fmt:
                    date_fmts.append((dr, dc, fmt))
    return edits, date_fmts


class RangeAxes:
    """COM-style ``Range.Rows`` or ``Range.Columns`` view supporting 1-based indexing and sizing."""

    def __init__(self, parent: Range, *, is_col: bool) -> None:
        self._parent = parent
        self._is_col = is_col

    @property
    def Count(self) -> int:
        if self._is_col:
            return self._parent._c1 - self._parent._c0 + 1
        return self._parent._r1 - self._parent._r0 + 1

    def Item(self, key: int | str) -> Range:
        p = self._parent
        if self._is_col:
            if isinstance(key, str):
                _, _r0, c0, _r1, c1 = parse_a1_ref(p._sheet, key if ":" in key else f"{key}:{key}")
                return Range(p._bridge, p._sheet, p._r0, c0, p._r1, c1, axis_hint="cols")
            idx1 = int(key)
            if idx1 < 1:
                raise IndexError(f"Column index must be >= 1, got {idx1}")
            c = p._c0 + idx1 - 1
            if c >= MAX_COLS:
                raise IndexError(f"Column out of bounds: {c + 1}")
            return Range(p._bridge, p._sheet, p._r0, c, p._r1, c, axis_hint="cols")
        if isinstance(key, str):
            _, r0, _c0, r1, _c1 = parse_a1_ref(p._sheet, key if ":" in key else f"{key}:{key}")
            return Range(p._bridge, p._sheet, r0, p._c0, r1, p._c1, axis_hint="rows")
        idx1 = int(key)
        if idx1 < 1:
            raise IndexError(f"Row index must be >= 1, got {idx1}")
        r = p._r0 + idx1 - 1
        if r >= MAX_ROWS:
            raise IndexError(f"Row out of bounds: {r + 1}")
        return Range(p._bridge, p._sheet, r, p._c0, r, p._c1, axis_hint="rows")

    def __call__(self, key: int | str) -> Range:
        return self.Item(key)

    def __getitem__(self, key: int | str) -> Range:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count

    def __iter__(self):
        cnt = self.Count
        for idx1 in range(1, cnt + 1):
            yield self.Item(idx1)

    @property
    def RowHeight(self) -> float | None:
        return self._parent.RowHeight

    @RowHeight.setter
    def RowHeight(self, value: float | None) -> None:
        self._parent.RowHeight = value

    @property
    def ColumnWidth(self) -> float | None:
        return self._parent.ColumnWidth

    @ColumnWidth.setter
    def ColumnWidth(self, value: float | None) -> None:
        self._parent.ColumnWidth = value

    @property
    def Hidden(self) -> bool:
        return self._parent.Hidden

    @Hidden.setter
    def Hidden(self, value: bool) -> None:
        p = self._parent
        if self._is_col:
            p._bridge.set_cols_hidden_range(p._c0, p._c1, bool(value), sheet=p._sheet)
        else:
            p._bridge.set_rows_hidden_range(p._r0, p._r1, bool(value), sheet=p._sheet)

    def AutoFit(self) -> None:
        if self._is_col:
            self._parent._autofit_columns()
        else:
            self._parent._autofit_rows()

    def Address(
        self,
        RowAbsolute: bool = True,  # noqa: N803
        ColumnAbsolute: bool = True,  # noqa: N803
        ReferenceStyle: int = 1,  # noqa: N803
        External: bool = False,  # noqa: N803
    ) -> str:
        return self._parent.Address(RowAbsolute, ColumnAbsolute, ReferenceStyle, External)

    def __getattr__(self, name: str) -> Any:
        return getattr(self._parent, name)


class Areas:
    """1-based COM ``Range.Areas`` collection supporting single and non-contiguous ranges."""

    def __init__(self, parent: Range) -> None:
        self._parent = parent

    @property
    def Count(self) -> int:
        return len(self._parent._areas)

    def Item(self, key: int) -> Range:
        idx1 = int(key)
        if idx1 < 1 or idx1 > len(self._parent._areas):
            raise IndexError(f"Area index out of range: {idx1}")
        ar0, ac0, ar1, ac1 = self._parent._areas[idx1 - 1]
        return Range(self._parent._bridge, self._parent._sheet, ar0, ac0, ar1, ac1)

    def __call__(self, key: int) -> Range:
        return self.Item(key)

    def __getitem__(self, key: int) -> Range:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count

    def __iter__(self):
        for idx1 in range(1, self.Count + 1):
            yield self.Item(idx1)


def _format_r1c1_cell(
    r0: int,
    c0: int,
    row_abs: bool,
    col_abs: bool,
    rel_r0: int,
    rel_c0: int,
) -> str:
    r_part = f"R{r0 + 1}" if row_abs else f"R[{r0 - rel_r0}]"
    c_part = f"C{c0 + 1}" if col_abs else f"C[{c0 - rel_c0}]"
    return f"{r_part}{c_part}"


def _format_area_r1c1(
    ar0: int,
    ac0: int,
    ar1: int,
    ac1: int,
    row_abs: bool,
    col_abs: bool,
    rel_r0: int,
    rel_c0: int,
) -> str:
    if ac0 == 0 and ac1 == MAX_COLS - 1 and not (ar0 == 0 and ar1 == MAX_ROWS - 1):
        p0 = f"R{ar0 + 1}" if row_abs else f"R[{ar0 - rel_r0}]"
        p1 = f"R{ar1 + 1}" if row_abs else f"R[{ar1 - rel_r0}]"
        return f"{p0}:{p1}"
    if ar0 == 0 and ar1 == MAX_ROWS - 1 and not (ac0 == 0 and ac1 == MAX_COLS - 1):
        p0 = f"C{ac0 + 1}" if col_abs else f"C[{ac0 - rel_c0}]"
        p1 = f"C{ac1 + 1}" if col_abs else f"C[{ac1 - rel_c0}]"
        return f"{p0}:{p1}"
    tl = _format_r1c1_cell(ar0, ac0, row_abs, col_abs, rel_r0, rel_c0)
    if ar0 == ar1 and ac0 == ac1:
        return tl
    br = _format_r1c1_cell(ar1, ac1, row_abs, col_abs, rel_r0, rel_c0)
    return f"{tl}:{br}"


class Range:
    """COM-style 1-based worksheet range proxy backed by ``WorkbookBridge``."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        sheet: str,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        *,
        areas: list[tuple[int, int, int, int]] | tuple[tuple[int, int, int, int], ...] | None = None,
        axis_hint: str | None = None,
    ) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._axis_hint = axis_hint
        if areas:
            norm_areas: list[tuple[int, int, int, int]] = []
            for ar0, ac0, ar1, ac1 in areas:
                na_r0, na_r1 = min(int(ar0), int(ar1)), max(int(ar0), int(ar1))
                na_c0, na_c1 = min(int(ac0), int(ac1)), max(int(ac0), int(ac1))
                if na_r0 < 0 or na_r1 >= MAX_ROWS or na_c0 < 0 or na_c1 >= MAX_COLS:
                    raise ValueError(
                        f"Range coordinates out of bounds: ({na_r0}, {na_c0})..({na_r1}, {na_c1})"
                    )
                norm_areas.append((na_r0, na_c0, na_r1, na_c1))
            self._areas: tuple[tuple[int, int, int, int], ...] = tuple(norm_areas)
            nr0, nc0, nr1, nc1 = self._areas[0]
        else:
            nr0, nr1 = min(int(r0), int(r1)), max(int(r0), int(r1))
            nc0, nc1 = min(int(c0), int(c1)), max(int(c0), int(c1))
            if nr0 < 0 or nr1 >= MAX_ROWS or nc0 < 0 or nc1 >= MAX_COLS:
                raise ValueError(
                    f"Range coordinates out of bounds: ({nr0}, {nc0})..({nr1}, {nc1})"
                )
            self._areas = ((nr0, nc0, nr1, nc1),)
        self._r0 = nr0
        self._c0 = nc0
        self._r1 = nr1
        self._c1 = nc1

    def _as_wf_ref(self) -> dict[str, Any]:
        return {
            "__hms_ref__": {
                "sheet": self._sheet,
                "r0": self._r0,
                "c0": self._c0,
                "r1": self._r1,
                "c1": self._c1,
            }
        }

    def _nrows(self) -> int:
        return self._r1 - self._r0 + 1

    def _ncols(self) -> int:
        return self._c1 - self._c0 + 1

    def _ensure_small(self) -> None:
        total = self.Count
        if total > _MAX_MATERIALIZED_CELLS:
            raise ValueError(
                f"Range {self.Address()} covers {total} cells (limit {_MAX_MATERIALIZED_CELLS})"
            )

    @property
    def Row(self) -> int:
        return self._r0 + 1

    @property
    def Column(self) -> int:
        return self._c0 + 1

    @property
    def Count(self) -> int:
        return sum((ar1 - ar0 + 1) * (ac1 - ac0 + 1) for ar0, ac0, ar1, ac1 in self._areas)

    @property
    def Areas(self) -> Areas:
        return Areas(self)

    def __iter__(self):
        self._ensure_small()
        for ar0, ac0, ar1, ac1 in self._areas:
            for r in range(ar0, ar1 + 1):
                for c in range(ac0, ac1 + 1):
                    yield Range(self._bridge, self._sheet, r, c, r, c)

    @property
    def CountLarge(self) -> int:
        return self.Count

    @property
    def Worksheet(self) -> Any:
        from .worksheet import Worksheet

        return Worksheet(self._bridge, self._sheet)

    @property
    def Rows(self) -> RangeAxes:
        return RangeAxes(self, is_col=False)

    @property
    def Columns(self) -> RangeAxes:
        return RangeAxes(self, is_col=True)

    @property
    def EntireRow(self) -> Range:
        return Range(
            self._bridge, self._sheet, self._r0, 0, self._r1, MAX_COLS - 1, axis_hint="rows"
        )

    @property
    def EntireColumn(self) -> Range:
        return Range(
            self._bridge, self._sheet, 0, self._c0, MAX_ROWS - 1, self._c1, axis_hint="cols"
        )

    def _resolve_cells_ref(
        self, row_index: int | None = None, col_index: int | None = None
    ) -> Range:
        if row_index is None and col_index is None:
            return self
        if col_index is None:
            idx1 = int(row_index)  # type: ignore[arg-type]
            if idx1 < 1:
                raise IndexError(f"1-based cell index must be >= 1, got {idx1}")
            dr, dc = divmod(idx1 - 1, self._ncols())
            r = self._r0 + dr
            c = self._c0 + dc
            return Range(self._bridge, self._sheet, r, c, r, c)
        r1 = int(row_index)  # type: ignore[arg-type]
        c1 = int(col_index)
        if r1 < 1 or c1 < 1:
            raise IndexError(f"Cells indices must be >= 1, got ({r1}, {c1})")
        r = self._r0 + r1 - 1
        c = self._c0 + c1 - 1
        return Range(self._bridge, self._sheet, r, c, r, c)

    def __call__(
        self, row_index: int | None = None, col_index: int | None = None
    ) -> Range:
        return self._resolve_cells_ref(row_index, col_index)

    def Item(
        self, row_index: int | None = None, col_index: int | None = None
    ) -> Range:
        return self._resolve_cells_ref(row_index, col_index)

    @property
    def Cells(self) -> Range:
        return self

    def Offset(self, RowOffset: int = 0, ColumnOffset: int = 0) -> Range:  # noqa: N803
        dr = int(RowOffset)
        dc = int(ColumnOffset)
        return Range(
            self._bridge,
            self._sheet,
            self._r0 + dr,
            self._c0 + dc,
            self._r1 + dr,
            self._c1 + dc,
        )

    def Resize(
        self,
        RowSize: int | None = None,  # noqa: N803
        ColumnSize: int | None = None,  # noqa: N803
    ) -> Range:
        nr = self._nrows() if RowSize is None else int(RowSize)
        nc = self._ncols() if ColumnSize is None else int(ColumnSize)
        if nr < 1 or nc < 1:
            raise ValueError(f"Resize dimensions must be >= 1, got ({nr}, {nc})")
        return Range(
            self._bridge,
            self._sheet,
            self._r0,
            self._c0,
            self._r0 + nr - 1,
            self._c0 + nc - 1,
        )

    def End(self, Direction: int | str) -> Range:  # noqa: N803
        if isinstance(Direction, XlDirection) or not isinstance(Direction, str):
            dir_arg: int | str = int(Direction)
        else:
            dir_arg = Direction
        r, c = self._bridge.find_end_cell(self._r0, self._c0, dir_arg, sheet=self._sheet)
        return Range(self._bridge, self._sheet, r, c, r, c)

    @property
    def CurrentRegion(self) -> Range:
        reg = self._bridge.detect_current_region(self._r0, self._c0, sheet=self._sheet)
        if reg is None:
            return Range(self._bridge, self._sheet, self._r0, self._c0, self._r0, self._c0)
        return Range(self._bridge, self._sheet, reg[0], reg[1], reg[2], reg[3])

    def Address(
        self,
        RowAbsolute: bool = True,  # noqa: N803
        ColumnAbsolute: bool = True,  # noqa: N803
        ReferenceStyle: int = 1,  # noqa: N803
        External: bool = False,  # noqa: N803
        RelativeTo: Any = None,  # noqa: N803
    ) -> str:
        row_abs = bool(RowAbsolute)
        col_abs = bool(ColumnAbsolute)
        rel_r0, rel_c0 = (0, 0)
        if RelativeTo is not None and hasattr(RelativeTo, "_r0"):
            rel_r0, rel_c0 = int(RelativeTo._r0), int(RelativeTo._c0)

        if int(ReferenceStyle) == -4150:
            bodies = [
                _format_area_r1c1(ar0, ac0, ar1, ac1, row_abs, col_abs, rel_r0, rel_c0)
                for ar0, ac0, ar1, ac1 in self._areas
            ]
        else:
            bodies = [
                format_range_a1(
                    ar0, ac0, ar1, ac1, row_abs=row_abs, col_abs=col_abs, sheet_prefix=None
                )
                for ar0, ac0, ar1, ac1 in self._areas
            ]
        joined = ",".join(bodies)
        if External:
            return f"{format_sheet_prefix(self._sheet)}!{joined}"
        return joined

    def _read_value(self, *, preserve_date: bool) -> Any:
        date_1904 = self._bridge.get_date_1904() if preserve_date else False
        if self._r0 == self._r1 and self._c0 == self._c1:
            val = self._bridge.get_cell_value(self._r0, self._c0, sheet=self._sheet)
            if not preserve_date:
                return val
            fmt = self._bridge.get_cell_style(self._r0, self._c0, sheet=self._sheet).get(
                "num_format", "General"
            )
            return cell_value_to_com(
                val, num_format=str(fmt), date_1904=date_1904, preserve_date=True
            )
        self._ensure_small()
        rows: list[tuple[Any, ...]] = []
        for r in range(self._r0, self._r1 + 1):
            row_vals: list[Any] = []
            for c in range(self._c0, self._c1 + 1):
                val = self._bridge.get_cell_value(r, c, sheet=self._sheet)
                if preserve_date:
                    fmt = self._bridge.get_cell_style(r, c, sheet=self._sheet).get(
                        "num_format", "General"
                    )
                    val = cell_value_to_com(
                        val, num_format=str(fmt), date_1904=date_1904, preserve_date=True
                    )
                row_vals.append(val)
            rows.append(tuple(row_vals))
        return tuple(rows)

    def _write_value(self, value: Any, *, apply_date_format: bool) -> None:
        self._ensure_small()
        date_1904 = self._bridge.get_date_1904()
        nrows, ncols = self._nrows(), self._ncols()
        rel_edits, rel_date_fmts = _extract_2d_or_scalar_patch(
            value, nrows, ncols, date_1904=date_1904
        )
        abs_edits = [(self._r0 + dr, self._c0 + dc, raw) for dr, dc, raw in rel_edits]
        if not abs_edits:
            return
        if not apply_date_format or not rel_date_fmts:
            if len(abs_edits) == 1:
                r, c, raw = abs_edits[0]
                self._bridge.set_cell_input(r, c, raw, sheet=self._sheet)
            else:
                self._bridge.set_range_inputs(abs_edits, sheet=self._sheet)
            return
        with self._bridge.undo_group("Set Range Value"):
            if len(abs_edits) == 1:
                r, c, raw = abs_edits[0]
                self._bridge.set_cell_input(r, c, raw, sheet=self._sheet)
            else:
                self._bridge.set_range_inputs(abs_edits, sheet=self._sheet)
            for dr, dc, fmt in rel_date_fmts:
                rr, cc = self._r0 + dr, self._c0 + dc
                cur_fmt = str(
                    self._bridge.get_cell_style(rr, cc, sheet=self._sheet).get(
                        "num_format", "General"
                    )
                )
                if cur_fmt in ("", "General") or not hms_excel_core.is_date_number_format(cur_fmt):
                    self._bridge.apply_style_range(
                        rr, cc, rr, cc, {"num_format": fmt}, sheet=self._sheet
                    )

    @property
    def Value(self) -> Any:
        return self._read_value(preserve_date=True)

    @Value.setter
    def Value(self, value: Any) -> None:
        self._write_value(value, apply_date_format=True)

    @property
    def Value2(self) -> Any:
        return self._read_value(preserve_date=False)

    @Value2.setter
    def Value2(self, value: Any) -> None:
        self._write_value(value, apply_date_format=False)

    @property
    def HasFormula(self) -> bool | None:
        if self._r0 == self._r1 and self._c0 == self._c1:
            return self._bridge.get_cell_formula(self._r0, self._c0, sheet=self._sheet) is not None
        self._ensure_small()
        seen_true = False
        seen_false = False
        for r in range(self._r0, self._r1 + 1):
            for c in range(self._c0, self._c1 + 1):
                if self._bridge.get_cell_formula(r, c, sheet=self._sheet) is not None:
                    seen_true = True
                else:
                    seen_false = True
                if seen_true and seen_false:
                    return None
        return seen_true

    @property
    def Formula(self) -> Any:
        if self._r0 == self._r1 and self._c0 == self._c1:
            return self._bridge.get_cell_raw(self._r0, self._c0, sheet=self._sheet)
        self._ensure_small()
        return tuple(
            tuple(self._bridge.get_cell_raw(r, c, sheet=self._sheet) for c in range(self._c0, self._c1 + 1))
            for r in range(self._r0, self._r1 + 1)
        )

    @Formula.setter
    def Formula(self, value: Any) -> None:
        self._write_value(value, apply_date_format=False)

    @property
    def Formula2(self) -> Any:
        return self.Formula

    @Formula2.setter
    def Formula2(self, value: Any) -> None:
        self.Formula = value

    @property
    def FormulaR1C1(self) -> Any:
        if self._r0 == self._r1 and self._c0 == self._c1:
            raw = self._bridge.get_cell_raw(self._r0, self._c0, sheet=self._sheet)
            return a1_to_r1c1(raw, self._r0, self._c0) if raw.startswith("=") else raw
        self._ensure_small()
        out_rows: list[tuple[str, ...]] = []
        for r in range(self._r0, self._r1 + 1):
            row_vals: list[str] = []
            for c in range(self._c0, self._c1 + 1):
                raw = self._bridge.get_cell_raw(r, c, sheet=self._sheet)
                row_vals.append(a1_to_r1c1(raw, r, c) if raw.startswith("=") else raw)
            out_rows.append(tuple(row_vals))
        return tuple(out_rows)

    @FormulaR1C1.setter
    def FormulaR1C1(self, value: Any) -> None:
        self._ensure_small()
        date_1904 = self._bridge.get_date_1904()
        rel_edits, _ = _extract_2d_or_scalar_patch(
            value, self._nrows(), self._ncols(), date_1904=date_1904
        )
        abs_edits: list[tuple[int, int, str]] = []
        for dr, dc, raw in rel_edits:
            rr, cc = self._r0 + dr, self._c0 + dc
            translated = r1c1_to_a1(raw, rr, cc) if raw.startswith("=") else raw
            abs_edits.append((rr, cc, translated))
        if len(abs_edits) == 1:
            r, c, raw = abs_edits[0]
            self._bridge.set_cell_input(r, c, raw, sheet=self._sheet)
        elif abs_edits:
            self._bridge.set_range_inputs(abs_edits, sheet=self._sheet)

    @property
    def Text(self) -> Any:
        if self._r0 == self._r1 and self._c0 == self._c1:
            return self._bridge.get_cell_display(self._r0, self._c0, sheet=self._sheet)
        self._ensure_small()
        first = self._bridge.get_cell_display(self._r0, self._c0, sheet=self._sheet)
        for r in range(self._r0, self._r1 + 1):
            for c in range(self._c0, self._c1 + 1):
                if self._bridge.get_cell_display(r, c, sheet=self._sheet) != first:
                    return None
        return first

    @property
    def NumberFormat(self) -> str:
        return str(
            self._bridge.get_cell_style(self._r0, self._c0, sheet=self._sheet).get(
                "num_format", "General"
            )
        )

    @NumberFormat.setter
    def NumberFormat(self, value: str | None) -> None:
        fmt = "General" if value is None or value == "" else str(value)
        self._bridge.apply_style_range(
            self._r0, self._c0, self._r1, self._c1, {"num_format": fmt}, sheet=self._sheet
        )

    @property
    def HorizontalAlignment(self) -> int:
        raw = str(
            self._bridge.get_cell_style(self._r0, self._c0, sheet=self._sheet)["alignment"].get(
                "horizontal", "general"
            )
        ).lower()
        return int(XlHAlign(_HALIGN_NAME_TO_CODE.get(raw, int(XlHAlign.xlHAlignGeneral))))

    @HorizontalAlignment.setter
    def HorizontalAlignment(self, value: Any) -> None:
        self._bridge.apply_style_range(
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            {"alignment": {"horizontal": value}},
            sheet=self._sheet,
        )

    @property
    def VerticalAlignment(self) -> int:
        raw = str(
            self._bridge.get_cell_style(self._r0, self._c0, sheet=self._sheet)["alignment"].get(
                "vertical", "bottom"
            )
        ).lower()
        return int(XlVAlign(_VALIGN_NAME_TO_CODE.get(raw, int(XlVAlign.xlVAlignBottom))))

    @VerticalAlignment.setter
    def VerticalAlignment(self, value: Any) -> None:
        self._bridge.apply_style_range(
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            {"alignment": {"vertical": value}},
            sheet=self._sheet,
        )

    @property
    def WrapText(self) -> bool:
        return bool(
            self._bridge.get_cell_style(self._r0, self._c0, sheet=self._sheet)["alignment"][
                "wrap_text"
            ]
        )

    @WrapText.setter
    def WrapText(self, value: bool) -> None:
        self._bridge.apply_style_range(
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            {"alignment": {"wrap_text": bool(value)}},
            sheet=self._sheet,
        )

    @property
    def ShrinkToFit(self) -> bool:
        return bool(
            self._bridge.get_cell_style(self._r0, self._c0, sheet=self._sheet)["alignment"][
                "shrink_to_fit"
            ]
        )

    @ShrinkToFit.setter
    def ShrinkToFit(self, value: bool) -> None:
        self._bridge.apply_style_range(
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            {"alignment": {"shrink_to_fit": bool(value)}},
            sheet=self._sheet,
        )

    @property
    def IndentLevel(self) -> int:
        return int(
            self._bridge.get_cell_style(self._r0, self._c0, sheet=self._sheet)["alignment"][
                "indent"
            ]
        )

    @IndentLevel.setter
    def IndentLevel(self, value: int) -> None:
        self._bridge.apply_style_range(
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            {"alignment": {"indent": int(value)}},
            sheet=self._sheet,
        )

    @property
    def Orientation(self) -> int:
        rot = int(
            self._bridge.get_cell_style(self._r0, self._c0, sheet=self._sheet)["alignment"][
                "text_rotation"
            ]
        )
        return -4166 if rot == 255 else rot

    @Orientation.setter
    def Orientation(self, value: int) -> None:
        v = int(value)
        rot = 255 if v == -4166 else v
        if not (-90 <= rot <= 90 or rot == 255):
            raise ValueError(f"Invalid Orientation angle: {value!r}")
        self._bridge.apply_style_range(
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            {"alignment": {"text_rotation": rot}},
            sheet=self._sheet,
        )

    @property
    def Locked(self) -> bool:
        return bool(
            self._bridge.get_cell_style(self._r0, self._c0, sheet=self._sheet)["protection"][
                "locked"
            ]
        )

    @Locked.setter
    def Locked(self, value: bool) -> None:
        self._bridge.apply_style_range(
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            {"protection": {"locked": bool(value)}},
            sheet=self._sheet,
        )

    @property
    def FormulaHidden(self) -> bool:
        return bool(
            self._bridge.get_cell_style(self._r0, self._c0, sheet=self._sheet)["protection"][
                "hidden"
            ]
        )

    @FormulaHidden.setter
    def FormulaHidden(self, value: bool) -> None:
        self._bridge.apply_style_range(
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            {"protection": {"hidden": bool(value)}},
            sheet=self._sheet,
        )

    @property
    def RowHeight(self) -> float | None:
        return self._bridge.get_uniform_row_height(self._r0, self._r1, sheet=self._sheet)

    @RowHeight.setter
    def RowHeight(self, value: float | None) -> None:
        h = 20.0 if value is None else float(value)
        self._bridge.set_row_heights_range(self._r0, self._r1, h, sheet=self._sheet)

    @property
    def ColumnWidth(self) -> float | None:
        return self._bridge.get_uniform_col_width(self._c0, self._c1, sheet=self._sheet)

    @ColumnWidth.setter
    def ColumnWidth(self, value: float | None) -> None:
        w = 64.0 if value is None else float(value)
        self._bridge.set_col_widths_range(self._c0, self._c1, w, sheet=self._sheet)

    def _is_column_axis_range(self) -> bool:
        if self._axis_hint == "cols":
            return True
        if self._axis_hint == "rows":
            return False
        return (
            self._r0 == 0
            and self._r1 == MAX_ROWS - 1
            and not (self._c0 == 0 and self._c1 == MAX_COLS - 1)
        )

    @property
    def Hidden(self) -> bool:
        if self._is_column_axis_range():
            return self._bridge.is_col_hidden(self._c0, sheet=self._sheet)
        return self._bridge.is_row_hidden(self._r0, sheet=self._sheet)

    @Hidden.setter
    def Hidden(self, value: bool) -> None:
        if self._is_column_axis_range():
            self._bridge.set_cols_hidden_range(
                self._c0, self._c1, bool(value), sheet=self._sheet
            )
        else:
            self._bridge.set_rows_hidden_range(
                self._r0, self._r1, bool(value), sheet=self._sheet
            )

    @property
    def Font(self) -> Font:
        return Font(
            self._bridge,
            self._sheet,
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            areas=self._areas,
        )

    @property
    def Interior(self) -> Interior:
        return Interior(
            self._bridge,
            self._sheet,
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            areas=self._areas,
        )

    @property
    def Borders(self) -> Borders:
        return Borders(
            self._bridge,
            self._sheet,
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            areas=self._areas,
        )

    @property
    def FormatConditions(self) -> FormatConditions:
        return FormatConditions(
            self._bridge,
            self._sheet,
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            areas=self._areas,
        )

    @property
    def Validation(self) -> Validation:
        return Validation(self._bridge, self._sheet, self._r0, self._c0, self._r1, self._c1)

    def Merge(self, Across: bool = False) -> None:  # noqa: N803
        if Across:
            with self._bridge.undo_group("Merge Across"):
                for r in range(self._r0, self._r1 + 1):
                    self._bridge.merge_cells(r, self._c0, r, self._c1, sheet=self._sheet)
        else:
            self._bridge.merge_cells(self._r0, self._c0, self._r1, self._c1, sheet=self._sheet)

    def UnMerge(self) -> None:
        self._bridge.unmerge_cells(self._r0, self._c0, self._r1, self._c1, sheet=self._sheet)

    @property
    def MergeCells(self) -> bool | None:
        merges = self._bridge.merged_ranges(self._sheet)
        covered = 0
        for mr0, mc0, mr1, mc1 in merges:
            ir0 = max(self._r0, mr0)
            ic0 = max(self._c0, mc0)
            ir1 = min(self._r1, mr1)
            ic1 = min(self._c1, mc1)
            if ir0 <= ir1 and ic0 <= ic1:
                covered += (ir1 - ir0 + 1) * (ic1 - ic0 + 1)
        if covered == 0:
            return False
        if covered >= self.Count:
            return True
        return None

    @MergeCells.setter
    def MergeCells(self, value: bool) -> None:
        if value:
            self.Merge()
        else:
            self.UnMerge()

    @property
    def MergeArea(self) -> Range:
        area = self._bridge.merge_containing(self._r0, self._c0, sheet=self._sheet)
        if area is None:
            return self
        return Range(self._bridge, self._sheet, area[0], area[1], area[2], area[3])

    def _spill_bounds_resolved(self) -> tuple[int, int, int, int] | None:
        origin = self._bridge.get_spill_origin(self._r0, self._c0, sheet=self._sheet)
        probe_r, probe_c = origin if origin is not None else (self._r0, self._c0)
        return self._bridge.get_spill_bounds(probe_r, probe_c, sheet=self._sheet)

    @property
    def HasSpill(self) -> bool:
        return self._spill_bounds_resolved() is not None

    @property
    def SpillingToRange(self) -> Range:
        bounds = self._spill_bounds_resolved()
        if bounds is None:
            raise ValueError("Range does not contain a dynamic array spill")
        return Range(self._bridge, self._sheet, bounds[0], bounds[1], bounds[2], bounds[3])

    @property
    def CurrentArray(self) -> Range:
        bounds = self._spill_bounds_resolved()
        if bounds is None:
            raise ValueError("Range is not part of an array formula")
        return Range(self._bridge, self._sheet, bounds[0], bounds[1], bounds[2], bounds[3])

    def ClearContents(self) -> None:
        edits: list[tuple[int, int, str]] = []
        for ar0, ac0, ar1, ac1 in self._areas:
            if ar0 == ar1 and ac0 == ac1:
                edits.append((ar0, ac0, ""))
            else:
                non_empty = self._bridge.iter_non_empty_cells(
                    ar0, ac0, ar1, ac1, sheet=self._sheet
                )
                edits.extend((r, c, "") for r, c, *_rest in non_empty)
        if len(edits) == 1 and len(self._areas) == 1 and self._r0 == self._r1 and self._c0 == self._c1:
            self._bridge.set_cell_input(edits[0][0], edits[0][1], "", sheet=self._sheet)
        elif edits:
            self._bridge.set_range_inputs(edits, sheet=self._sheet)

    def ClearFormats(self) -> None:
        patch = {
            "font": None,
            "fill": None,
            "borders": None,
            "alignment": None,
            "num_format": None,
            "protection": None,
        }
        if len(self._areas) == 1:
            self._bridge.apply_style_range(
                self._r0, self._c0, self._r1, self._c1, patch, sheet=self._sheet
            )
            return
        with self._bridge.undo_group("Clear Formats"):
            for ar0, ac0, ar1, ac1 in self._areas:
                self._bridge.apply_style_range(
                    ar0, ac0, ar1, ac1, patch, sheet=self._sheet
                )

    def ClearComments(self) -> None:
        comments = self._bridge.list_comments(self._sheet)
        targets = [
            (int(cm["row"]), int(cm["col"]))
            for cm in comments
            if any(
                ar0 <= int(cm["row"]) <= ar1 and ac0 <= int(cm["col"]) <= ac1
                for ar0, ac0, ar1, ac1 in self._areas
            )
        ]
        for r, c in targets:
            self._bridge.delete_comment(r, c, sheet=self._sheet)

    def Clear(self) -> None:
        with self._bridge.undo_group("Clear Range"):
            self.ClearContents()
            self.ClearFormats()
            self.ClearComments()

    def AddComment(self, Text: str = "") -> None:  # noqa: N803
        self._bridge.set_comment(self._r0, self._c0, str(Text), sheet=self._sheet)

    @property
    def Comment(self) -> str | None:
        return self._bridge.get_cell_comment(self._r0, self._c0, sheet=self._sheet)

    def Copy(self, Destination: Range | None = None) -> bool:  # noqa: N803
        self._ensure_small()
        snap = self._bridge.copy_rich_snapshot(
            (self._r0, self._c0, self._r1, self._c1), sheet=self._sheet, cut=False
        )
        snap["cut"] = False
        snap["source_sheet"] = self._sheet
        if Destination is None:
            self._store_clipboard_snapshot(snap)
            return True
        if not isinstance(Destination, Range) and not (
            hasattr(Destination, "_r0")
            and hasattr(Destination, "_c0")
            and hasattr(Destination, "_nrows")
            and hasattr(Destination, "_ncols")
        ):
            raise TypeError("Destination must be a Range")
        nrows, ncols = self._nrows(), self._ncols()
        dst_rows, dst_cols = int(Destination._nrows()), int(Destination._ncols())
        dr_tile = dst_rows if (dst_rows > nrows and dst_rows % nrows == 0) else nrows
        dc_tile = dst_cols if (dst_cols > ncols and dst_cols % ncols == 0) else ncols
        dst_bridge = getattr(Destination, "_bridge", self._bridge)
        with dst_bridge.undo_group("Copy Range"):
            for tr in range(Destination._r0, Destination._r0 + dr_tile, nrows):
                for tc in range(Destination._c0, Destination._c0 + dc_tile, ncols):
                    if tr >= MAX_ROWS or tc >= MAX_COLS:
                        continue
                    dst_bridge.apply_rich_paste(
                        snap,
                        tr,
                        tc,
                        dst_sheet=Destination._sheet,
                        paste_mode="all",
                    )
        return True

    def Cut(self, Destination: Range | None = None) -> bool:  # noqa: N803
        self._ensure_small()
        snap = self._bridge.copy_rich_snapshot(
            (self._r0, self._c0, self._r1, self._c1), sheet=self._sheet, cut=True
        )
        snap["cut"] = True
        snap["source_sheet"] = self._sheet
        snap["source_bridge_ref"] = weakref.ref(self._bridge)
        if Destination is None:
            self._store_clipboard_snapshot(snap)
            return True
        if not isinstance(Destination, Range) and not (
            hasattr(Destination, "_r0")
            and hasattr(Destination, "_c0")
            and hasattr(Destination, "_nrows")
            and hasattr(Destination, "_ncols")
        ):
            raise TypeError("Destination must be a Range")
        dst_bridge = getattr(Destination, "_bridge", self._bridge)
        same_bridge = dst_bridge is self._bridge
        with dst_bridge.undo_group("Cut Range"):
            dst_bridge.apply_rich_paste(
                snap,
                Destination._r0,
                Destination._c0,
                dst_sheet=Destination._sheet,
                paste_mode="all",
                clear_cut_source=same_bridge,
            )
            if not same_bridge:
                self.Clear()
        self._clear_clipboard_snapshot()
        return True

    def _clear_clipboard_snapshot(self) -> None:
        app = self._resolve_owning_app()
        if app is not None:
            app._copy_clipboard = None
            for wb in app._workbooks:
                wb._bridge._com_copy_snapshot = None
        else:
            self._bridge._com_copy_snapshot = None

    def _resolve_owning_app(self) -> Any:
        ref = getattr(self._bridge, "_com_application", None)
        if callable(ref):
            try:
                return ref()
            except Exception:
                return None
        return None

    def _store_clipboard_snapshot(self, snap: dict[str, Any]) -> None:
        if "source_bridge_ref" not in snap:
            snap["source_bridge_ref"] = weakref.ref(self._bridge)
        self._bridge._com_copy_snapshot = snap
        app = self._resolve_owning_app()
        if app is not None:
            app._copy_clipboard = snap

    def _load_clipboard_snapshot(self) -> dict[str, Any] | None:
        app = self._resolve_owning_app()
        if app is not None:
            return app._copy_clipboard
        return getattr(self._bridge, "_com_copy_snapshot", None)

    @staticmethod
    def _coerce_paste_mode(paste: Any) -> str:
        if paste is None:
            return "all"
        if isinstance(paste, str):
            norm = paste.strip().lower().replace("-", "_").replace(" ", "_")
            str_map = {
                "all": "all",
                "xlpasteall": "all",
                "formulas": "formulas",
                "xlpasteformulas": "formulas",
                "values": "values",
                "xlpastevalues": "values",
                "formats": "formats",
                "xlpasteformats": "formats",
                "comments": "comments",
                "xlpastecomments": "comments",
                "validation": "validation",
                "xlpastevalidation": "validation",
                "all_except_borders": "all_except_borders",
                "xlpasteallexceptborders": "all_except_borders",
                "col_widths": "col_widths",
                "xlpastecolumnwidths": "col_widths",
                "formulas_numfmt": "formulas_numfmt",
                "xlpasteformulasandnumberformats": "formulas_numfmt",
                "values_numfmt": "values_numfmt",
                "xlpastevaluesandnumberformats": "values_numfmt",
            }
            if norm in str_map:
                return str_map[norm]
        code = int(paste)
        code_map = {
            int(XlPasteType.xlPasteAll): "all",
            int(XlPasteType.xlPasteFormulas): "formulas",
            int(XlPasteType.xlPasteValues): "values",
            int(XlPasteType.xlPasteFormats): "formats",
            int(XlPasteType.xlPasteComments): "comments",
            int(XlPasteType.xlPasteValidation): "validation",
            int(XlPasteType.xlPasteAllExceptBorders): "all_except_borders",
            int(XlPasteType.xlPasteColumnWidths): "col_widths",
            int(XlPasteType.xlPasteFormulasAndNumberFormats): "formulas_numfmt",
            int(XlPasteType.xlPasteValuesAndNumberFormats): "values_numfmt",
            int(XlPasteType.xlPasteAllUsingSourceTheme): "all",
            int(XlPasteType.xlPasteAllMergingConditionalFormats): "all",
        }
        if code in code_map:
            return code_map[code]
        raise ValueError(f"Unsupported XlPasteType: {paste!r}")

    @staticmethod
    def _coerce_paste_operation(op: Any) -> str:
        if op is None:
            return "none"
        if isinstance(op, str):
            norm = op.strip().lower()
            if norm in ("none", "xlpastespecialoperationnone"):
                return "none"
            if norm in ("add", "xlpastespecialoperationadd"):
                return "add"
            if norm in ("subtract", "xlpastespecialoperationsubtract"):
                return "subtract"
            if norm in ("multiply", "xlpastespecialoperationmultiply"):
                return "multiply"
            if norm in ("divide", "xlpastespecialoperationdivide"):
                return "divide"
        code = int(op)
        op_map = {
            int(XlPasteSpecialOperation.xlPasteSpecialOperationNone): "none",
            int(XlPasteSpecialOperation.xlPasteSpecialOperationAdd): "add",
            int(XlPasteSpecialOperation.xlPasteSpecialOperationSubtract): "subtract",
            int(XlPasteSpecialOperation.xlPasteSpecialOperationMultiply): "multiply",
            int(XlPasteSpecialOperation.xlPasteSpecialOperationDivide): "divide",
        }
        if code in op_map:
            return op_map[code]
        raise ValueError(f"Unsupported XlPasteSpecialOperation: {op!r}")

    def PasteSpecial(
        self,
        Paste: int | str = -4104,  # noqa: N803
        Operation: int | str = -4142,  # noqa: N803
        SkipBlanks: bool = False,  # noqa: N803
        Transpose: bool = False,  # noqa: N803
    ) -> bool:
        """Paste clipboard snapshot with Excel ``Range.PasteSpecial`` modes and operations."""
        snap = self._load_clipboard_snapshot()
        if snap is None:
            raise RuntimeError("PasteSpecial failed: clipboard is empty")
        mode = self._coerce_paste_mode(Paste)
        op = self._coerce_paste_operation(Operation)
        skip = bool(SkipBlanks)
        trans = bool(Transpose)
        sr0, sc0, sr1, sc1 = (int(v) for v in snap["range"])
        src_h = max(1, sr1 - sr0 + 1)
        src_w = max(1, sc1 - sc0 + 1)
        eff_h, eff_w = (src_w, src_h) if trans else (src_h, src_w)
        dst_h, dst_w = self._nrows(), self._ncols()
        tile_r = dst_h if (dst_h > eff_h and dst_h % eff_h == 0) else eff_h
        tile_c = dst_w if (dst_w > eff_w and dst_w % eff_w == 0) else eff_w
        pasted_rects: list[tuple[int, int, int, int]] = []

        with self._bridge.undo_group("PasteSpecial"):
            for tr in range(self._r0, self._r0 + tile_r, eff_h):
                for tc in range(self._c0, self._c0 + tile_c, eff_w):
                    if mode == "col_widths":
                        src_sheet = str(snap["sheet"])
                        count = src_w if not trans else src_h
                        for dc in range(count):
                            if tc + dc < MAX_COLS:
                                w_px = self._bridge.get_col_width(
                                    (sr0 + dc) if trans else (sc0 + dc), sheet=src_sheet
                                )
                                self._bridge.set_col_width(tc + dc, w_px, sheet=self._sheet)
                    elif mode == "validation":
                        src_sheet = str(snap["sheet"])
                        for dr in range(src_h):
                            for dc in range(src_w):
                                tdr, tdc = (dc, dr) if trans else (dr, dc)
                                dst_r, dst_c = tr + tdr, tc + tdc
                                if dst_r >= MAX_ROWS or dst_c >= MAX_COLS:
                                    continue
                                val_spec = self._bridge.get_validation_at(
                                    sr0 + dr, sc0 + dc, sheet=src_sheet
                                )
                                if val_spec is not None:
                                    self._bridge.set_validation(
                                        (dst_r, dst_c, dst_r, dst_c),
                                        val_spec,
                                        sheet=self._sheet,
                                    )
                                elif not skip and (
                                    self._bridge.get_validation_at(dst_r, dst_c, sheet=self._sheet)
                                    is not None
                                ):
                                    self._bridge.delete_validation(
                                        dst_r, dst_c, dst_r, dst_c, sheet=self._sheet
                                    )
                    else:
                        self._bridge.apply_rich_paste(
                            snap,
                            tr,
                            tc,
                            dst_sheet=self._sheet,
                            paste_mode=mode,
                            operation=op,
                            skip_blanks=skip,
                            transpose=trans,
                            clear_cut_source=False,
                        )
                    pasted_rects.append((tr, tc, tr + eff_h - 1, tc + eff_w - 1))
        if bool(snap.get("cut", False)) or str(snap.get("mode", "")).lower() == "cut":
            src_sheet = str(snap.get("source_sheet") or snap.get("sheet") or self._sheet)
            src_ref = snap.get("source_bridge_ref")
            src_bridge = src_ref() if callable(src_ref) else self._bridge
            if src_bridge is not None:
                same_target = (
                    src_bridge is self._bridge and src_sheet.lower() == self._sheet.lower()
                )
                if not same_target:
                    Range(src_bridge, src_sheet, sr0, sc0, sr1, sc1).Clear()
                else:
                    for sr in range(sr0, sr1 + 1):
                        for sc in range(sc0, sc1 + 1):
                            if not any(
                                pr0 <= sr <= pr1 and pc0 <= sc <= pc1
                                for pr0, pc0, pr1, pc1 in pasted_rects
                            ):
                                Range(src_bridge, src_sheet, sr, sc, sr, sc).Clear()
            self._clear_clipboard_snapshot()
        return True

    def _contains_coord(self, row: int, col: int) -> bool:
        return any(ar0 <= row <= ar1 and ac0 <= col <= ac1 for ar0, ac0, ar1, ac1 in self._areas)

    @staticmethod
    def _coerce_look_in(look_in: Any) -> str:
        if look_in is None:
            return "values"
        if isinstance(look_in, str):
            norm = look_in.strip().lower()
            if norm in ("formulas", "xlformulas", "xlformulas2"):
                return "formulas"
            if norm in ("values", "xlvalues"):
                return "values"
            if norm in ("comments", "xlcomments"):
                return "comments"
        code = int(look_in)
        if code in (int(XlFindLookIn.xlFormulas), int(XlFindLookIn.xlFormulas2)):
            return "formulas"
        if code == int(XlFindLookIn.xlValues):
            return "values"
        if code in (int(XlFindLookIn.xlComments), int(XlFindLookIn.xlCommentsThreaded)):
            return "comments"
        raise ValueError(f"Unsupported XlFindLookIn: {look_in!r}")

    @staticmethod
    def _coerce_look_at(look_at: Any) -> bool:
        if look_at is None:
            return False
        if isinstance(look_at, str):
            norm = look_at.strip().lower()
            if norm in ("whole", "xlwhole"):
                return True
            if norm in ("part", "xlpart"):
                return False
        return int(look_at) == int(XlLookAt.xlWhole)

    @staticmethod
    def _coerce_by_columns(search_order: Any) -> bool:
        if search_order is None:
            return False
        if isinstance(search_order, str):
            norm = search_order.strip().lower()
            if norm in ("columns", "by_columns", "xlbycolumns"):
                return True
            if norm in ("rows", "by_rows", "xlbyrows"):
                return False
        return int(search_order) == int(XlSearchOrder.xlByColumns)

    @staticmethod
    def _coerce_after_coord(after: Any) -> tuple[int, int] | None:
        if after is None:
            return None
        if hasattr(after, "_r0") and hasattr(after, "_c0"):
            return int(after._r0), int(after._c0)
        if hasattr(after, "Row") and hasattr(after, "Column"):
            return int(after.Row) - 1, int(after.Column) - 1
        raise TypeError("After must be a Range")

    @staticmethod
    def _coerce_search_direction(direction: Any) -> int:
        if direction is None:
            return int(XlSearchDirection.xlNext)
        if isinstance(direction, str):
            norm = direction.strip().lower()
            if norm in ("previous", "prev", "xlprevious"):
                return int(XlSearchDirection.xlPrevious)
            if norm in ("next", "xlnext"):
                return int(XlSearchDirection.xlNext)
        return int(direction)

    def _run_find_scan(
        self,
        state: dict[str, Any],
        *,
        after: Any = None,
        direction: Any = 1,
        use_last_found: bool = False,
    ) -> Range | None:
        query = str(state["query"])
        if query == "":
            return None
        by_cols = bool(state["by_columns"])
        matches = [
            (int(r), int(c))
            for _sh, r, c, _d, _raw, _f in self._bridge.find_cells(
                query,
                match_case=bool(state["match_case"]),
                match_entire_cell=bool(state["match_entire_cell"]),
                look_in=str(state["look_in"]),
                by_columns=by_cols,
                whole_workbook=False,
                sheet=self._sheet,
            )
            if self._contains_coord(int(r), int(c))
        ]
        if not matches:
            return None
        key_fn = (lambda rc: (rc[1], rc[0])) if by_cols else (lambda rc: (rc[0], rc[1]))
        matches.sort(key=key_fn)
        after_rc = self._coerce_after_coord(after)
        if after_rc is not None:
            anchor_rc = after_rc
        elif use_last_found and state.get("last_found") is not None:
            anchor_rc = (int(state["last_found"][0]), int(state["last_found"][1]))
        else:
            anchor_rc = (self._r0, self._c0)
        anchor_key = key_fn(anchor_rc)

        dir_code = self._coerce_search_direction(direction)
        if dir_code == int(XlSearchDirection.xlPrevious):
            picked = next((rc for rc in reversed(matches) if key_fn(rc) < anchor_key), matches[-1])
        else:
            picked = next((rc for rc in matches if key_fn(rc) > anchor_key), matches[0])
        state["last_found"] = picked
        return Range(self._bridge, self._sheet, picked[0], picked[1], picked[0], picked[1])

    def Find(
        self,
        What: Any,  # noqa: N803
        After: Any = None,  # noqa: N803
        LookIn: int | str = -4163,  # noqa: N803
        LookAt: int | str = 2,  # noqa: N803
        SearchOrder: int | str = 1,  # noqa: N803
        SearchDirection: int = 1,  # noqa: N803
        MatchCase: bool = False,  # noqa: N803
        MatchByte: bool = False,  # noqa: N803
        SearchFormat: Any = None,  # noqa: N803
    ) -> Range | None:
        """Find first matching cell within this range matching Excel ``Range.Find``."""
        del MatchByte, SearchFormat
        if isinstance(What, (dt.datetime, dt.date)):
            query = What.isoformat()
        elif What is None:
            query = ""
        else:
            query = str(What)
        state = {
            "query": query,
            "look_in": self._coerce_look_in(LookIn),
            "match_entire_cell": self._coerce_look_at(LookAt),
            "by_columns": self._coerce_by_columns(SearchOrder),
            "match_case": bool(MatchCase),
        }
        cache = getattr(self._bridge, "_com_last_find", None)
        if cache is None:
            cache = {}
            self._bridge._com_last_find = cache
        cache[(self._sheet.lower(), self._areas)] = state
        return self._run_find_scan(state, after=After, direction=SearchDirection)

    def FindNext(self, After: Any = None) -> Range | None:  # noqa: N803
        """Repeat the previous ``Range.Find`` search forward after ``After``."""
        cache = getattr(self._bridge, "_com_last_find", None) or {}
        state = cache.get((self._sheet.lower(), self._areas))
        if not state:
            return None
        return self._run_find_scan(
            state,
            after=After,
            direction=int(XlSearchDirection.xlNext),
            use_last_found=True,
        )

    def FindPrevious(self, After: Any = None) -> Range | None:  # noqa: N803
        """Repeat the previous ``Range.Find`` search backward before ``After``."""
        cache = getattr(self._bridge, "_com_last_find", None) or {}
        state = cache.get((self._sheet.lower(), self._areas))
        if not state:
            return None
        return self._run_find_scan(
            state,
            after=After,
            direction=int(XlSearchDirection.xlPrevious),
            use_last_found=True,
        )

    def Replace(
        self,
        What: Any,  # noqa: N803
        Replacement: Any,  # noqa: N803
        LookAt: int | str = 2,  # noqa: N803
        SearchOrder: int | str = 1,  # noqa: N803
        MatchCase: bool = False,  # noqa: N803
        MatchByte: bool = False,  # noqa: N803
        SearchFormat: Any = None,  # noqa: N803
        ReplaceFormat: Any = None,  # noqa: N803
    ) -> bool:
        """Replace matching contents within this range matching Excel ``Range.Replace``."""
        del MatchByte, SearchFormat, ReplaceFormat
        query = "" if What is None else str(What)
        repl = "" if Replacement is None else str(Replacement)
        if not query:
            return True
        entire = self._coerce_look_at(LookAt)
        by_cols = self._coerce_by_columns(SearchOrder)
        case = bool(MatchCase)
        if (
            len(self._areas) == 1
            and self._r0 == 0
            and self._c0 == 0
            and self._r1 == MAX_ROWS - 1
            and self._c1 == MAX_COLS - 1
        ):
            self._bridge.replace_all(
                query,
                repl,
                match_case=case,
                match_entire_cell=entire,
                look_in="formulas",
                by_columns=by_cols,
                whole_workbook=False,
                sheet=self._sheet,
            )
            return True
        matches = [
            (int(r), int(c))
            for _sh, r, c, _d, _raw, _f in self._bridge.find_cells(
                query,
                match_case=case,
                match_entire_cell=entire,
                look_in="formulas",
                by_columns=by_cols,
                whole_workbook=False,
                sheet=self._sheet,
            )
            if self._contains_coord(int(r), int(c))
        ]
        if matches:
            with self._bridge.undo_group("COM Replace"):
                for r, c in matches:
                    self._bridge.replace_one(
                        r,
                        c,
                        query,
                        repl,
                        match_case=case,
                        match_entire_cell=entire,
                        look_in="formulas",
                        sheet=self._sheet,
                    )
        return True

    @staticmethod
    def _merge_coords_to_rects(coords: list[tuple[int, int]]) -> list[tuple[int, int, int, int]]:
        if not coords:
            return []
        uniq = sorted({(int(r), int(c)) for r, c in coords})
        row_groups: dict[int, list[tuple[int, int]]] = {}
        cur_r, cur_c0, cur_c1 = uniq[0][0], uniq[0][1], uniq[0][1]
        for r, c in uniq[1:]:
            if r == cur_r and c == cur_c1 + 1:
                cur_c1 = c
            else:
                row_groups.setdefault(cur_r, []).append((cur_c0, cur_c1))
                cur_r, cur_c0, cur_c1 = r, c, c
        row_groups.setdefault(cur_r, []).append((cur_c0, cur_c1))

        rects: list[tuple[int, int, int, int]] = []
        open_rects: dict[tuple[int, int], tuple[int, int]] = {}
        prev_r: int | None = None
        for r in sorted(row_groups):
            if prev_r is not None and r != prev_r + 1:
                for (c0, c1), (r0, r1) in open_rects.items():
                    rects.append((r0, c0, r1, c1))
                open_rects.clear()
            spans = set(row_groups[r])
            next_open: dict[tuple[int, int], tuple[int, int]] = {}
            for span, (r0, r1) in open_rects.items():
                if span in spans and r1 + 1 == r:
                    next_open[span] = (r0, r)
                else:
                    rects.append((r0, span[0], r1, span[1]))
            for span in spans:
                if span not in next_open:
                    next_open[span] = (r, r)
            open_rects = next_open
            prev_r = r
        for (c0, c1), (r0, r1) in open_rects.items():
            rects.append((r0, c0, r1, c1))
        rects.sort(key=lambda rect: (rect[0], rect[1], rect[2], rect[3]))
        return rects

    def SpecialCells(
        self,
        Type: int | str,  # noqa: N803
        Value: int | str | None = None,  # noqa: N803
    ) -> Range:
        """Return sub-Range matching ``XlCellType`` and optional ``XlSpecialCellsValue`` bitmask."""
        if isinstance(Type, str):
            norm_t = Type.strip()
        else:
            norm_t = int(Type)
        val_mask = None if Value is None else int(Value)
        if val_mask is not None and not (1 <= val_mask <= 31):
            raise ValueError(f"Unsupported XlSpecialCellsValue bitmask: {Value!r}")
        scope_ranges = None if self.Count == 1 else list(self._areas)
        coords = self._bridge.go_to_special(
            norm_t,
            scope_ranges,
            sheet=self._sheet,
            select=False,
            value_mask=val_mask,
        )
        if not coords:
            raise RuntimeError("No cells were found.")
        areas = self._merge_coords_to_rects(coords)
        return Range(self._bridge, self._sheet, *areas[0], areas=areas)

    def _autofit_columns(self) -> None:
        used = self._bridge.used_range(self._sheet)
        r_max = used[1][0] if used is not None else self._r1
        non_empty = self._bridge.iter_non_empty_cells(
            0 if self._r0 == 0 and self._r1 == MAX_ROWS - 1 else self._r0,
            self._c0,
            r_max if self._r1 == MAX_ROWS - 1 else self._r1,
            self._c1,
            sheet=self._sheet,
        )
        max_len_by_col: dict[int, int] = {}
        for r, c, disp, _raw_val in non_empty:
            text = disp if isinstance(disp, str) else self._bridge.get_cell_display(r, c, sheet=self._sheet)
            max_len_by_col[c] = max(max_len_by_col.get(c, 0), len(text))
        limit_cols = min(self._c1 + 1, self._c0 + 256)
        for c in range(self._c0, limit_cols):
            ch_len = max_len_by_col.get(c, 8)
            width_px = max(64.0, min(420.0, ch_len * 8.0 + 16.0))
            self._bridge.set_col_width(c, width_px, sheet=self._sheet)

    def _autofit_rows(self) -> None:
        used = self._bridge.used_range(self._sheet)
        c_max = used[1][1] if used is not None else self._c1
        non_empty = self._bridge.iter_non_empty_cells(
            self._r0,
            0 if self._c0 == 0 and self._c1 == MAX_COLS - 1 else self._c0,
            self._r1,
            c_max if self._c1 == MAX_COLS - 1 else self._c1,
            sheet=self._sheet,
        )
        max_lines_by_row: dict[int, int] = {}
        for r, c, disp, _raw_val in non_empty:
            text = disp if isinstance(disp, str) else self._bridge.get_cell_display(r, c, sheet=self._sheet)
            lines = max(1, text.count("\n") + 1)
            max_lines_by_row[r] = max(max_lines_by_row.get(r, 1), lines)
        limit_rows = min(self._r1 + 1, self._r0 + 256)
        for r in range(self._r0, limit_rows):
            lines = max_lines_by_row.get(r, 1)
            height_px = max(20.0, min(400.0, lines * 18.0 + 4.0))
            self._bridge.set_row_height(r, height_px, sheet=self._sheet)

    def AutoFit(self) -> None:
        if self._r0 == 0 and self._r1 == MAX_ROWS - 1:
            self._autofit_columns()
        elif self._c0 == 0 and self._c1 == MAX_COLS - 1:
            self._autofit_rows()
        else:
            self._autofit_columns()
            self._autofit_rows()

    def AutoFilter(
        self,
        Field: int | None = None,  # noqa: N803
        Criteria1: Any = None,  # noqa: N803
        Operator: int | str = 7,  # noqa: N803
        Criteria2: Any = None,  # noqa: N803
        VisibleDropDown: bool = True,  # noqa: N803
    ) -> None:
        del VisibleDropDown
        if Field is None and Criteria1 is None and Criteria2 is None:
            info = self._bridge.get_auto_filter_info(row=self._r0, col=self._c0, sheet=self._sheet)
            if info is not None and info.get("range") == (self._r0, self._c0, self._r1, self._c1):
                self._bridge.toggle_auto_filter(
                    self._r0, self._c0, self._r1, self._c1, enable=False, sheet=self._sheet
                )
            else:
                self._bridge.toggle_auto_filter(
                    self._r0, self._c0, self._r1, self._c1, enable=True, sheet=self._sheet
                )
            return

        info = self._bridge.get_auto_filter_info(row=self._r0, col=self._c0, sheet=self._sheet)
        table_name = info.get("table_name") if info else None
        if info is None:
            info = self._bridge.toggle_auto_filter(
                self._r0, self._c0, self._r1, self._c1, enable=True, sheet=self._sheet
            )
            table_name = info.get("table_name") if info else None

        col_id = max(0, int(Field) - 1) if Field is not None else 0
        op_code = int(Operator) if Operator is not None and not isinstance(Operator, str) else 7
        if Criteria1 is None and Criteria2 is None and op_code not in (12, 13):
            self._bridge.clear_column_filter(col_id, table_name=table_name, sheet=self._sheet)
            return
        rule = _build_com_filter_rule(Criteria1, Operator, Criteria2)
        self._bridge.apply_column_filter(col_id, rule, table_name=table_name, sheet=self._sheet)

    def _resolve_sort_col_offset(self, key: Any) -> int:
        if isinstance(key, Range):
            if key._c0 < self._c0 or key._c0 > self._c1:
                raise ValueError("Sort key must lie within sort range columns")
            return key._c0 - self._c0
        if isinstance(key, str):
            _, _, c0, _, _ = parse_a1_ref(self._sheet, key)
            return max(0, c0 - self._c0)
        idx1 = int(key)
        return max(0, idx1 - 1)

    def Sort(
        self,
        Key1: Any = None,  # noqa: N803
        Order1: int | str = 1,  # noqa: N803
        Key2: Any = None,  # noqa: N803
        Type: Any = None,  # noqa: N803
        Order2: int | str = 1,  # noqa: N803
        Key3: Any = None,  # noqa: N803
        Order3: int | str = 1,  # noqa: N803
        Header: int = 2,  # noqa: N803
        OrderCustom: int = 1,  # noqa: N803
        MatchCase: bool = False,  # noqa: N803
        Orientation: int = 1,  # noqa: N803
        SortMethod: int = 1,  # noqa: N803
        DataOption1: int = 0,  # noqa: N803
        DataOption2: int = 0,  # noqa: N803
        DataOption3: int = 0,  # noqa: N803
    ) -> None:
        del Type, OrderCustom, Orientation, SortMethod, DataOption1, DataOption2, DataOption3
        o1 = 1 if Order1 is None else Order1
        o2 = 1 if Order2 is None else Order2
        o3 = 1 if Order3 is None else Order3
        keys: list[dict[str, Any]] = []
        if Key1 is not None:
            keys.append({"col_offset": self._resolve_sort_col_offset(Key1), "order": o1})
        else:
            keys.append({"col_offset": 0, "order": o1})
        if Key2 is not None:
            keys.append({"col_offset": self._resolve_sort_col_offset(Key2), "order": o2})
        if Key3 is not None:
            keys.append({"col_offset": self._resolve_sort_col_offset(Key3), "order": o3})
        has_header = False if Header is None else (int(Header) == 1)
        self._bridge.sort_range(
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            keys,
            has_header=has_header,
            case_sensitive=bool(MatchCase),
            sheet=self._sheet,
        )

    def RemoveDuplicates(
        self,
        Columns: int | list[int] | tuple[int, ...] | None = None,  # noqa: N803
        Header: int = 1,  # noqa: N803
    ) -> dict[str, Any]:
        if Columns is None:
            col_offsets = list(range(self._ncols()))
        elif isinstance(Columns, (list, tuple)):
            col_offsets = [int(c) - 1 for c in Columns]
        else:
            col_offsets = [int(Columns) - 1]
        return self._bridge.remove_duplicates(
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            col_offsets,
            has_header=int(Header) == 1,
            sheet=self._sheet,
        )

    def Select(self) -> None:
        self._bridge.set_active_sheet(self._sheet)
        self._bridge.set_selection(
            (self._r0, self._c0), [(self._r0, self._c0, self._r1, self._c1)]
        )

    def Activate(self) -> None:
        self.Select()

    def Calculate(self) -> None:
        self._bridge.recalculate()

    def _resolve_table_input_coord(self, ref: Any) -> tuple[int, int] | None:
        if ref is None:
            return None
        if hasattr(ref, "_r0") and hasattr(ref, "_c0"):
            if hasattr(ref, "_sheet") and str(ref._sheet).lower() != str(self._sheet).lower():
                raise ValueError("Data Table input cell must be on the same worksheet")
            return int(ref._r0), int(ref._c0)
        if isinstance(ref, str):
            target_sh, (r0, c0), _ = self._bridge.resolve_reference_targets(
                ref, _default_sheet=self._sheet
            )
            if target_sh.lower() != str(self._sheet).lower():
                raise ValueError("Data Table input cell must be on the same worksheet")
            return int(r0), int(c0)
        if isinstance(ref, (tuple, list)) and len(ref) == 2:
            return int(ref[0]), int(ref[1])
        raise ValueError(f"Unsupported Data Table input reference: {ref!r}")

    def Table(
        self,
        RowInput: Any = None,  # noqa: N803
        ColumnInput: Any = None,  # noqa: N803
    ) -> bool:
        """Create a What-If Data Table over this range matching Excel ``Range.Table``."""
        ri = self._resolve_table_input_coord(RowInput)
        ci = self._resolve_table_input_coord(ColumnInput)
        self._bridge.set_data_table(
            self._r0,
            self._c0,
            self._r1,
            self._c1,
            row_input=ri,
            col_input=ci,
            sheet=self._sheet,
        )
        return True

    @property
    def ShowDetail(self) -> bool | None:
        """PivotTable expand/collapse or Drill-Down indicator for active cell in Pivot range."""
        for pt in self._bridge.list_pivot_tables(self._sheet):
            fp = pt.get("occupied_bounds") or pt.get("location_bounds") or pt.get("footprint")
            if fp and len(fp) == 4 and fp[0] <= self._r0 <= fp[2] and fp[1] <= self._c0 <= fp[3]:
                for eb in pt.get("expand_buttons") or []:
                    if int(eb.get("row", -1)) == self._r0 and int(eb.get("col", -1)) == self._c0:
                        return not bool(eb.get("collapsed", False))
                return True
        return None

    @ShowDetail.setter
    def ShowDetail(self, value: bool) -> None:
        for pt in self._bridge.list_pivot_tables(self._sheet):
            fp = pt.get("occupied_bounds") or pt.get("location_bounds") or pt.get("footprint")
            if fp and len(fp) == 4 and fp[0] <= self._r0 <= fp[2] and fp[1] <= self._c0 <= fp[3]:
                pid = int(pt["id"])
                for eb in pt.get("expand_buttons") or []:
                    if int(eb.get("row", -1)) == self._r0 and int(eb.get("col", -1)) == self._c0:
                        self._bridge.set_pivot_item_detail(
                            pid,
                            str(eb["field_name"]),
                            str(eb["item_label"]),
                            show_detail=bool(value),
                        )
                        return
                if bool(value):
                    self._bridge.drill_down_pivot_cell(pid, (self._r0, self._c0), switch=True)
                return
        raise ValueError("Range is not inside a PivotTable")

    @property
    def DisplayFormat(self) -> DisplayFormatObj:
        return DisplayFormatObj(self._bridge, self._sheet, self._r0, self._c0)

    @property
    def SparklineGroups(self) -> SparklineGroups:
        return SparklineGroups(
            self._bridge,
            self._sheet,
            location_rect=(self._r0, self._c0, self._r1, self._c1),
        )

    def TextToColumns(
        self,
        Destination: Range | None = None,  # noqa: N803
        DataType: int | str = 1,  # noqa: N803
        TextQualifier: int | str = 1,  # noqa: N803
        ConsecutiveDelimiter: bool = False,  # noqa: N803
        Tab: bool = False,  # noqa: N803
        Semicolon: bool = False,  # noqa: N803
        Comma: bool = False,  # noqa: N803
        Space: bool = False,  # noqa: N803
        Other: bool = False,  # noqa: N803
        OtherChar: str = "",  # noqa: N803
        FieldInfo: Any = None,  # noqa: N803
        DecimalSeparator: str = ".",  # noqa: N803
        ThousandsSeparator: str = ",",  # noqa: N803
        TrailingMinusNumbers: bool = True,  # noqa: N803
    ) -> bool:
        """Split this column range into multiple columns matching Excel ``Range.TextToColumns``."""
        del DecimalSeparator, ThousandsSeparator, TrailingMinusNumbers
        if isinstance(DataType, str):
            norm_dt = DataType.strip().lower()
            mode = "fixed" if norm_dt in ("fixed", "fixed_width", "xlfixedwidth", "2") else "delimited"
        else:
            mode = "fixed" if int(DataType) == 2 else "delimited"

        if isinstance(TextQualifier, str):
            norm_tq = TextQualifier.strip().lower()
            if norm_tq in ("single", "xlsinglequote", "'", "2"):
                tq: str | None = "'"
            elif norm_tq in ("none", "xlnone", "-4142"):
                tq = None
            else:
                tq = '"'
        else:
            tq_code = int(TextQualifier)
            tq = "'" if tq_code == 2 else (None if tq_code == -4142 else '"')

        delims = ""
        if Tab:
            delims += "\t"
        if Semicolon:
            delims += ";"
        if Comma:
            delims += ","
        if Space:
            delims += " "
        if Other and OtherChar:
            delims += str(OtherChar)
        if mode == "delimited" and not delims:
            delims = "\t"

        break_positions: list[int] | None = None
        if mode == "fixed" and FieldInfo is not None:
            breaks = [
                int(pair[0])
                for pair in FieldInfo
                if isinstance(pair, (tuple, list)) and pair and int(pair[0]) > 0
            ]
            break_positions = sorted(set(breaks))

        if Destination is not None and hasattr(Destination, "_c0"):
            dst_sheet = str(getattr(Destination, "_sheet", self._sheet))
            dst_r0 = int(getattr(Destination, "_r0", self._r0))
            dst_c0 = int(Destination._c0)
            dst_bridge = getattr(Destination, "_bridge", self._bridge)
            if (
                dst_bridge is not self._bridge
                or dst_sheet.lower() != self._sheet.lower()
                or dst_r0 != self._r0
            ):
                nrows = self._r1 - self._r0 + 1
                edits = [
                    (
                        dst_r0 + offset,
                        dst_c0,
                        self._bridge.get_cell_display(self._r0 + offset, self._c0, sheet=self._sheet),
                    )
                    for offset in range(nrows)
                ]
                dst_bridge.set_range_inputs(edits, sheet=dst_sheet)
                dst_bridge.text_to_columns(
                    dst_r0,
                    dst_c0,
                    dst_r0 + nrows - 1,
                    mode=mode,
                    delimiters=delims,
                    consecutive_delims_as_one=bool(ConsecutiveDelimiter),
                    text_qualifier=tq,
                    break_positions=break_positions,
                    dest_col=dst_c0,
                    sheet=dst_sheet,
                )
                return True
            dest_col: int | None = dst_c0
        else:
            dest_col = None
        self._bridge.text_to_columns(
            self._r0,
            self._c0,
            self._r1,
            mode=mode,
            delimiters=delims,
            consecutive_delims_as_one=bool(ConsecutiveDelimiter),
            text_qualifier=tq,
            break_positions=break_positions,
            dest_col=dest_col,
            sheet=self._sheet,
        )
        return True

    def __repr__(self) -> str:
        return f"<Range {self.Address(External=True)}>"
