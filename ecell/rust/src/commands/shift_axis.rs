use std::collections::{BTreeSet, HashMap, HashSet};
use std::ops::ControlFlow;

use crate::formula::{shift_formula_structural, ShiftScope};
use crate::grid::cf::{normalize_sqref, shift_rule_formulas_structural, ConditionalFormatRule};
use crate::grid::drawing::{AnchorKind, AnchorPlacement, AnchorPoint, DrawingKind, DrawingObject};
use crate::grid::pivot::{PivotCache, PivotTable};
use crate::grid::protection::ProtectedRange;
use crate::grid::sparkline::SparklineGroup;
use crate::grid::validation::ValidationRule;
use crate::grid::{
    AutoFilterState, CellComment, CellCoord, CellHyperlink, CellRecord, ChartSpec, DefinedName,
    ExcelTable, GridError, SheetPermission, SortSpec, Workbook,
};

use super::macro_rec::{MacroAction, MacroActionKind};
use super::Command;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ShiftAxis {
    Row,
    Col,
}

impl ShiftAxis {
    const fn max_extent(self) -> u32 {
        match self {
            Self::Row => crate::MAX_ROWS,
            Self::Col => crate::MAX_COLS as u32,
        }
    }

    const fn coord_idx(self, c: CellCoord) -> u32 {
        match self {
            Self::Row => c.row,
            Self::Col => c.col as u32,
        }
    }

    const fn with_coord_idx(self, c: CellCoord, idx: u32) -> CellCoord {
        match self {
            Self::Row => CellCoord {
                row: idx,
                col: c.col,
            },
            Self::Col => CellCoord {
                row: c.row,
                col: idx as u16,
            },
        }
    }

    /// Index on the other axis.
    const fn cross_idx(self, c: CellCoord) -> u32 {
        match self {
            Self::Row => c.col as u32,
            Self::Col => c.row,
        }
    }

    const fn with_cross_idx(self, c: CellCoord, idx: u32) -> CellCoord {
        match self {
            Self::Row => CellCoord {
                row: c.row,
                col: idx as u16,
            },
            Self::Col => CellCoord {
                row: idx,
                col: c.col,
            },
        }
    }

    const fn oob_err(self, v: u32) -> GridError {
        match self {
            Self::Row => GridError::RowOutOfBounds {
                row: v,
                max: crate::MAX_ROWS,
            },
            Self::Col => GridError::ColOutOfBounds {
                col: v as u16,
                max: crate::MAX_COLS,
            },
        }
    }

    const fn noun(self) -> &'static str {
        match self {
            Self::Row => "rows",
            Self::Col => "columns",
        }
    }

    const fn insert_perm(self) -> SheetPermission {
        match self {
            Self::Row => SheetPermission::InsertRows,
            Self::Col => SheetPermission::InsertColumns,
        }
    }

    const fn delete_perm(self) -> SheetPermission {
        match self {
            Self::Row => SheetPermission::DeleteRows,
            Self::Col => SheetPermission::DeleteColumns,
        }
    }

    fn shift_val(self, v: u32, delta: i32) -> Result<u32, GridError> {
        let nv = v as i64 + delta as i64;
        if nv < 0 || nv >= self.max_extent() as i64 {
            return Err(self.oob_err(v));
        }
        Ok(nv as u32)
    }
}

/// The columns (rows, when cells go sideways) that are shifted; `None` for all of them.
#[derive(Debug, Clone, Copy)]
struct Band {
    axis: ShiftAxis,
    lines: Option<(u32, u32)>,
}

impl Band {
    fn holds(self, c: CellCoord) -> bool {
        self.lines
            .is_none_or(|(lo, hi)| (lo..=hi).contains(&self.axis.cross_idx(c)))
    }

    fn holds_rect(self, rect: (CellCoord, CellCoord)) -> bool {
        self.holds(rect.0) && self.holds(rect.1)
    }

    fn touches(self, rect: (CellCoord, CellCoord)) -> bool {
        self.lines.is_none_or(|(lo, hi)| {
            self.axis.cross_idx(rect.0) <= hi && self.axis.cross_idx(rect.1) >= lo
        })
    }

    /// Only shapes that lie wholly over shifted cells go with them.
    fn holds_drawing(self, d: &DrawingObject) -> bool {
        let line = |pt: AnchorPoint| match self.axis {
            ShiftAxis::Row => pt.col as u32,
            ShiftAxis::Col => pt.row,
        };
        self.lines.is_none_or(|(lo, hi)| match &d.anchor {
            AnchorKind::Absolute { .. } => false,
            AnchorKind::OneCell { from, .. } => (lo..=hi).contains(&line(*from)),
            AnchorKind::TwoCell { from, to, .. } => line(*from) >= lo && line(*to) <= hi,
        })
    }

    /// Like `shift_sqref_axis`; the parts beside the band stay where they are.
    fn shift_sqref(
        self,
        sqref: &[(CellCoord, CellCoord)],
        start: u32,
        delta: i32,
        del_start: Option<u32>,
    ) -> Result<Vec<(CellCoord, CellCoord)>, GridError> {
        let axis = self.axis;
        let Some((lo, hi)) = self.lines else {
            return shift_sqref_axis(sqref, axis, start, delta, del_start, true);
        };
        let first = del_start.unwrap_or(start);
        let mut out = Vec::with_capacity(sqref.len());
        for &(tl, br) in sqref {
            if !self.touches((tl, br)) || axis.coord_idx(br) < first {
                out.push((tl, br));
                continue;
            }
            let (a, b) = (axis.cross_idx(tl), axis.cross_idx(br));
            if a < lo {
                out.push((tl, axis.with_cross_idx(br, lo - 1)));
            }
            if b > hi {
                out.push((axis.with_cross_idx(tl, hi + 1), br));
            }
            let inside = (
                axis.with_cross_idx(tl, a.max(lo)),
                axis.with_cross_idx(br, b.min(hi)),
            );
            out.extend(shift_sqref_axis(
                &[inside],
                axis,
                start,
                delta,
                del_start,
                true,
            )?);
        }
        Ok(out)
    }
}

fn shift_expr_preserving_eq(
    raw: &str,
    formula_sheet: &str,
    target_sheet: &str,
    axis: ShiftAxis,
    start: u32,
    delta: i32,
    scope: ShiftScope,
) -> String {
    let trimmed = raw.trim();
    if trimmed.is_empty() || delta == 0 {
        return raw.to_string();
    }
    let has_eq = trimmed.starts_with('=');
    let eq_form = if has_eq {
        trimmed.to_string()
    } else {
        format!("={trimmed}")
    };
    let (min_row, min_col) = match axis {
        ShiftAxis::Row => (Some(start), None),
        ShiftAxis::Col => (None, Some(start as u16)),
    };
    let shifted = shift_formula_structural(
        &eq_form,
        formula_sheet,
        target_sheet,
        min_row,
        min_col,
        delta,
        scope,
    );
    if has_eq {
        shifted
    } else {
        shifted.strip_prefix('=').unwrap_or(&shifted).to_string()
    }
}

fn shift_axis_band_intervals(
    bands: &[(u32, u32, f64)],
    axis: ShiftAxis,
    start_idx: u32,
    delta: i32,
    del_start: Option<u32>,
) -> Result<Vec<(u32, u32, f64)>, GridError> {
    let max_extent = axis.max_extent();
    let mut out: Vec<(u32, u32, f64)> = Vec::with_capacity(bands.len() + 2);
    let keep_cut = del_start.unwrap_or(start_idx);
    for &(a, b, v) in bands {
        if a == 0 && b == max_extent - 1 {
            out.push((0, max_extent - 1, v));
            continue;
        }
        if a < keep_cut {
            out.push((a, b.min(keep_cut - 1), v));
        }
        if b >= start_idx {
            let sa = a.max(start_idx);
            if delta > 0 && b == max_extent - 1 {
                let nsa = (sa as i64 + delta as i64).min(max_extent as i64 - 1) as u32;
                out.push((nsa, max_extent - 1, v));
            } else {
                let nsa = axis.shift_val(sa, delta)?;
                let nsb = axis.shift_val(b, delta)?;
                out.push((nsa, nsb, v));
            }
        }
    }
    out.sort_by_key(|&(a, _, _)| a);
    let mut merged: Vec<(u32, u32, f64)> = Vec::with_capacity(out.len());
    for (a, b, v) in out {
        if let Some(last) = merged.last_mut() {
            if last.1.saturating_add(1) >= a && last.2.to_bits() == v.to_bits() {
                last.1 = last.1.max(b);
                continue;
            }
        }
        merged.push((a, b, v));
    }
    Ok(merged)
}

fn shift_hidden_band_intervals(
    bands: &[(u32, u32)],
    axis: ShiftAxis,
    start_idx: u32,
    delta: i32,
    del_start: Option<u32>,
) -> Result<Vec<(u32, u32)>, GridError> {
    let tagged: Vec<(u32, u32, f64)> = bands.iter().map(|&(a, b)| (a, b, 1.0)).collect();
    Ok(
        shift_axis_band_intervals(&tagged, axis, start_idx, delta, del_start)?
            .into_iter()
            .map(|(a, b, _)| (a, b))
            .collect(),
    )
}

fn shift_sqref_axis(
    sqref: &[(CellCoord, CellCoord)],
    axis: ShiftAxis,
    start_idx: u32,
    delta: i32,
    del_start: Option<u32>,
    clamp_edge: bool,
) -> Result<Vec<(CellCoord, CellCoord)>, GridError> {
    let max_extent = axis.max_extent();
    let shift_br_val = |tl_v: u32, br_v: u32| -> Result<u32, GridError> {
        if clamp_edge && delta > 0 {
            return Ok((br_v as i64 + delta as i64).min(max_extent as i64 - 1) as u32);
        }
        if br_v == max_extent - 1 && (delta > 0 || (delta < 0 && tl_v == 0)) {
            Ok(max_extent - 1)
        } else {
            axis.shift_val(br_v, delta)
        }
    };
    let mut out = Vec::with_capacity(sqref.len());
    for &(tl, br) in sqref {
        let ta = axis.coord_idx(tl);
        let ba = axis.coord_idx(br);
        if ta >= start_idx {
            if clamp_edge && delta > 0 && (ta as i64 + delta as i64) >= max_extent as i64 {
                continue;
            }
            let ntl = axis.shift_val(ta, delta)?;
            let nbr = shift_br_val(ta, ba)?.max(ntl);
            out.push((axis.with_coord_idx(tl, ntl), axis.with_coord_idx(br, nbr)));
        } else if ba >= start_idx {
            if delta > 0 {
                let nbr = shift_br_val(ta, ba)?.max(ta);
                out.push((tl, axis.with_coord_idx(br, nbr)));
            } else if let Some(ds) = del_start {
                let nbr = shift_br_val(ta, ba)?;
                let ntl = if ta < ds { ta } else { ds };
                out.push((
                    axis.with_coord_idx(tl, ntl),
                    axis.with_coord_idx(br, nbr.max(ntl)),
                ));
            }
        } else if let Some(ds) = del_start {
            if ba < ds {
                out.push((tl, br));
            } else if ta < ds {
                out.push((tl, axis.with_coord_idx(br, ds.saturating_sub(1).max(ta))));
            }
        } else {
            out.push((tl, br));
        }
    }
    Ok(out)
}

fn guard_rect_on_axis(
    rect: (CellCoord, CellCoord),
    axis: ShiftAxis,
    start: u32,
    delta: i32,
    del_start: Option<u32>,
    label: &str,
    allow_full_end_clamp: bool,
) -> Result<(), GridError> {
    let (tl, br) = rect;
    let ta = axis.coord_idx(tl);
    let ba = axis.coord_idx(br);
    if ta < start && ba >= start {
        return Err(GridError::InvalidDataTool(format!(
            "cannot shift {} across {label}",
            axis.noun()
        )));
    }
    if let Some(ds) = del_start {
        if ba >= ds && ta < start {
            return Err(GridError::InvalidDataTool(format!(
                "cannot shift {} over {label} in deleted zone",
                axis.noun()
            )));
        }
    }
    if ta >= start {
        let _ = axis.shift_val(ta, delta)?;
        if !(allow_full_end_clamp && ba == axis.max_extent() - 1 && delta > 0) {
            let _ = axis.shift_val(ba, delta)?;
        }
    }
    Ok(())
}

/// Moves, stretches or shrinks `rect` as Excel does for rows/columns inserted or deleted inside it.
/// Returns `None` when all of it is deleted.
fn stretch_rect(
    rect: (CellCoord, CellCoord),
    axis: ShiftAxis,
    start: u32,
    delta: i32,
    del_start: Option<u32>,
) -> Result<Option<(CellCoord, CellCoord)>, GridError> {
    let (ta, ba) = (axis.coord_idx(rect.0), axis.coord_idx(rect.1));
    let ds = del_start.unwrap_or(start);
    if ta >= ds && ba < start {
        return Ok(None);
    }
    let ntl = if ta >= start {
        axis.shift_val(ta, delta)?
    } else {
        ta.min(ds)
    };
    let nbr = if ba >= start {
        if delta > 0 && ba == axis.max_extent() - 1 {
            ba
        } else {
            axis.shift_val(ba, delta)?
        }
    } else if ba >= ds {
        ds - 1
    } else {
        ba
    };
    Ok(Some((
        axis.with_coord_idx(rect.0, ntl),
        axis.with_coord_idx(rect.1, nbr),
    )))
}

/// New offset of a filter/sort column of a range that starts at `first`; `None` if it is deleted.
fn stretch_col_offset(
    off: u16,
    first: u16,
    axis: ShiftAxis,
    start: u32,
    delta: i32,
    del_start: Option<u32>,
) -> Result<Option<u16>, GridError> {
    if axis == ShiftAxis::Row {
        return Ok(Some(off));
    }
    let move_col = |c: u16| -> Result<Option<u32>, GridError> {
        let c = c as u32;
        if c >= start {
            axis.shift_val(c, delta).map(Some)
        } else if del_start.is_some_and(|ds| c >= ds) {
            Ok(None)
        } else {
            Ok(Some(c))
        }
    };
    let new_first = move_col(first)?.or(del_start).unwrap_or(first as u32);
    Ok(move_col(first + off)?.map(|c| (c - new_first) as u16))
}

fn stretch_sort(
    spec: &SortSpec,
    axis: ShiftAxis,
    start: u32,
    delta: i32,
    del_start: Option<u32>,
) -> Result<Option<SortSpec>, GridError> {
    let Some(range) = stretch_rect(spec.range, axis, start, delta, del_start)? else {
        return Ok(None);
    };
    let mut next = spec.clone();
    next.range = range;
    next.keys.clear();
    for key in &spec.keys {
        let first = spec.range.0.col;
        if let Some(off) = stretch_col_offset(key.col_offset, first, axis, start, delta, del_start)?
        {
            let mut key = key.clone();
            key.col_offset = off;
            next.keys.push(key);
        }
    }
    Ok((!next.keys.is_empty()).then_some(next))
}

/// Filter after the shift; `None` when its header row (or all of it) is deleted, as in Excel.
fn stretch_filter(
    af: &AutoFilterState,
    axis: ShiftAxis,
    start: u32,
    delta: i32,
    del_start: Option<u32>,
) -> Result<Option<AutoFilterState>, GridError> {
    let head = af.range.0.row;
    if axis == ShiftAxis::Row && del_start.is_some_and(|ds| head >= ds && head < start) {
        return Ok(None);
    }
    let Some(range) = stretch_rect(af.range, axis, start, delta, del_start)? else {
        return Ok(None);
    };
    let mut next = af.clone();
    next.range = range;
    next.columns.clear();
    for (&off, rule) in &af.columns {
        let first = af.range.0.col;
        if let Some(noff) = stretch_col_offset(off, first, axis, start, delta, del_start)? {
            next.columns.insert(noff, rule.clone());
        }
    }
    next.sort_state = match &af.sort_state {
        Some(ss) => stretch_sort(ss, axis, start, delta, del_start)?,
        None => None,
    };
    Ok(Some(next))
}

/// Table after the shift. Rows can be added or removed among its data rows; its header, its last
/// data row and its columns cannot. `None` when all of it is deleted.
fn stretch_table(
    tbl: &ExcelTable,
    axis: ShiftAxis,
    start: u32,
    delta: i32,
    del_start: Option<u32>,
) -> Result<Option<ExcelTable>, GridError> {
    let (ta, ba) = (axis.coord_idx(tbl.range.0), axis.coord_idx(tbl.range.1));
    let ds = del_start.unwrap_or(start);
    let Some(range) = stretch_rect(tbl.range, axis, start, delta, del_start)? else {
        return Ok(None);
    };
    let inside = if delta > 0 {
        ta < start && ba >= start
    } else {
        ba >= ds && ta < start
    };
    if inside {
        let head = tbl.header_row_count as u32;
        let foot = tbl.totals_row_count as u32;
        let refused = axis == ShiftAxis::Col
            || (delta < 0 && (ds < ta + head || start > ba + 1 - foot))
            || range.1.row + 1 - range.0.row <= head + foot;
        if refused {
            return Err(GridError::InvalidDataTool(format!(
                "cannot shift {} across an Excel Table",
                axis.noun()
            )));
        }
    }
    let mut next = tbl.clone();
    next.range = range;
    if let Some(af) = &tbl.auto_filter {
        next.auto_filter = stretch_filter(af, axis, start, delta, del_start)?;
    }
    Ok(Some(next))
}

fn shift_rect_if_ge(
    rect: &mut (CellCoord, CellCoord),
    axis: ShiftAxis,
    start: u32,
    delta: i32,
    allow_full_end_clamp: bool,
) -> Result<bool, GridError> {
    let ta = axis.coord_idx(rect.0);
    if ta < start {
        return Ok(false);
    }
    let ba = axis.coord_idx(rect.1);
    let ntl = axis.shift_val(ta, delta)?;
    let nbr = if allow_full_end_clamp && ba == axis.max_extent() - 1 && delta > 0 {
        ba
    } else {
        axis.shift_val(ba, delta)?
    };
    rect.0 = axis.with_coord_idx(rect.0, ntl);
    rect.1 = axis.with_coord_idx(rect.1, nbr);
    Ok(true)
}

fn shift_anchor_point_axis(
    pt: AnchorPoint,
    axis: ShiftAxis,
    idx: u32,
    zero_off: bool,
) -> AnchorPoint {
    match axis {
        ShiftAxis::Row => AnchorPoint {
            row: idx,
            row_off_emu: if zero_off { 0 } else { pt.row_off_emu },
            ..pt
        },
        ShiftAxis::Col => AnchorPoint {
            col: idx as u16,
            col_off_emu: if zero_off { 0 } else { pt.col_off_emu },
            ..pt
        },
    }
}

fn anchor_axis_idx(pt: AnchorPoint, axis: ShiftAxis) -> u32 {
    match axis {
        ShiftAxis::Row => pt.row,
        ShiftAxis::Col => pt.col as u32,
    }
}

fn shift_drawing_on_axis(
    obj: &DrawingObject,
    axis: ShiftAxis,
    start: u32,
    delta: i32,
    del_start: Option<u32>,
) -> Result<Option<DrawingObject>, GridError> {
    let mut next = obj.clone();
    let max_idx = axis.max_extent() - 1;
    let clamp_delta = |v: u32| -> Result<u32, GridError> {
        if delta > 0 {
            Ok((v as i64 + delta as i64).min(max_idx as i64) as u32)
        } else {
            axis.shift_val(v, delta)
        }
    };
    match &mut next.anchor {
        AnchorKind::Absolute { .. } => {}
        AnchorKind::OneCell { from, .. } => {
            let fa = anchor_axis_idx(*from, axis);
            if fa >= start {
                let nfa = axis.shift_val(fa, delta)?;
                *from = shift_anchor_point_axis(*from, axis, nfa, false);
            } else if del_start.is_some_and(|ds| fa >= ds) {
                return Ok(None);
            }
        }
        AnchorKind::TwoCell { from, to, edit_as } => {
            if *edit_as == AnchorPlacement::FreeFloating {
                return Ok(Some(next));
            }
            let fa = anchor_axis_idx(*from, axis);
            let ta = anchor_axis_idx(*to, axis);
            if let Some(ds) = del_start {
                if fa >= ds && ta < start {
                    return Ok(None);
                }
            }
            if *edit_as == AnchorPlacement::Move {
                if fa >= start {
                    let nfa = axis.shift_val(fa, delta)?;
                    let nta = clamp_delta(ta)?.max(nfa);
                    *from = shift_anchor_point_axis(*from, axis, nfa, false);
                    *to = shift_anchor_point_axis(*to, axis, nta, false);
                } else if let Some(ds) = del_start {
                    if fa >= ds {
                        let nta = if ta >= start { clamp_delta(ta)? } else { ds };
                        *from = shift_anchor_point_axis(*from, axis, ds, true);
                        *to = shift_anchor_point_axis(*to, axis, nta.max(ds), ta < start);
                    } else if ta >= ds && ta < start {
                        *to =
                            shift_anchor_point_axis(*to, axis, ds.saturating_sub(1).max(fa), true);
                    }
                }
            } else {
                let (nfa, zero_from) = if fa >= start {
                    (axis.shift_val(fa, delta)?, false)
                } else if let Some(ds) = del_start {
                    if fa >= ds {
                        (ds, true)
                    } else {
                        (fa, false)
                    }
                } else {
                    (fa, false)
                };
                let (mut nta, zero_to) = if ta >= start {
                    (clamp_delta(ta)?, false)
                } else if let Some(ds) = del_start {
                    if ta >= ds {
                        (ds.saturating_sub(1), true)
                    } else {
                        (ta, false)
                    }
                } else {
                    (ta, false)
                };
                if nta < nfa {
                    nta = nfa;
                }
                *from = shift_anchor_point_axis(*from, axis, nfa, zero_from);
                *to = shift_anchor_point_axis(*to, axis, nta, zero_to);
            }
        }
    }
    next.validate()?;
    Ok(Some(next))
}

#[derive(Debug, Clone)]
struct ShiftAxisState {
    axis: ShiftAxis,
    sheet: String,
    start: u32,
    delta: i32,
    band: Band,
    record_changes: Vec<(CellCoord, Option<CellRecord>, Option<CellRecord>)>,
    override_changes: Vec<(CellCoord, bool, bool)>,
    comment_changes: Vec<(CellCoord, Option<CellComment>, Option<CellComment>)>,
    hyperlink_changes: Vec<(CellCoord, Option<CellHyperlink>, Option<CellHyperlink>)>,
    cross_sheet_formula_changes: Vec<(String, CellCoord, Option<CellRecord>, Option<CellRecord>)>,
    prev_spill_origins: Option<HashMap<CellCoord, (u32, u16)>>,
    next_spill_origins: Option<HashMap<CellCoord, (u32, u16)>>,
    prev_spill_targets: Option<HashMap<CellCoord, CellCoord>>,
    next_spill_targets: Option<HashMap<CellCoord, CellCoord>>,
    prev_axis_sizes: Option<HashMap<u32, f64>>,
    next_axis_sizes: Option<HashMap<u32, f64>>,
    prev_axis_size_bands: Option<Vec<(u32, u32, f64)>>,
    next_axis_size_bands: Option<Vec<(u32, u32, f64)>>,
    prev_axis_styles: Option<HashMap<u32, u32>>,
    next_axis_styles: Option<HashMap<u32, u32>>,
    prev_manual_hidden: Option<HashSet<u32>>,
    next_manual_hidden: Option<HashSet<u32>>,
    prev_manual_hidden_bands: Option<Vec<(u32, u32)>>,
    next_manual_hidden_bands: Option<Vec<(u32, u32)>>,
    prev_filter_hidden: Option<HashSet<u32>>,
    next_filter_hidden: Option<HashSet<u32>>,
    prev_outlines: Option<HashMap<u32, u8>>,
    next_outlines: Option<HashMap<u32, u8>>,
    prev_collapsed: Option<HashSet<u32>>,
    next_collapsed: Option<HashSet<u32>>,
    prev_merges: Option<Vec<(CellCoord, CellCoord)>>,
    next_merges: Option<Vec<(CellCoord, CellCoord)>>,
    sheet_table_changes: Vec<(String, Vec<ExcelTable>, Vec<ExcelTable>)>,
    prev_sheet_af: Option<Option<AutoFilterState>>,
    next_sheet_af: Option<Option<AutoFilterState>>,
    prev_sheet_sort: Option<Option<SortSpec>>,
    next_sheet_sort: Option<Option<SortSpec>>,
    sheet_cf_changes: Vec<(
        String,
        Vec<ConditionalFormatRule>,
        Vec<ConditionalFormatRule>,
    )>,
    sheet_dv_changes: Vec<(String, Vec<ValidationRule>, Vec<ValidationRule>)>,
    prev_breaks: Option<BTreeSet<u32>>,
    next_breaks: Option<BTreeSet<u32>>,
    prev_drawings: Option<Vec<DrawingObject>>,
    next_drawings: Option<Vec<DrawingObject>>,
    sheet_camera_changes: Vec<(String, Vec<DrawingObject>, Vec<DrawingObject>)>,
    sheet_sparkline_changes: Vec<(String, Vec<SparklineGroup>, Vec<SparklineGroup>)>,
    prev_protected_ranges: Option<Vec<ProtectedRange>>,
    next_protected_ranges: Option<Vec<ProtectedRange>>,
    prev_freeze_panes: Option<(u32, u16)>,
    next_freeze_panes: Option<(u32, u16)>,
    prev_split_panes: Option<(u32, u16)>,
    next_split_panes: Option<(u32, u16)>,
    prev_defined_names: Option<Vec<DefinedName>>,
    next_defined_names: Option<Vec<DefinedName>>,
    prev_charts: Option<Vec<ChartSpec>>,
    next_charts: Option<Vec<ChartSpec>>,
    prev_pivot_tables: Option<Vec<PivotTable>>,
    next_pivot_tables: Option<Vec<PivotTable>>,
    prev_pivot_caches: Option<Vec<PivotCache>>,
    next_pivot_caches: Option<Vec<PivotCache>>,
    affected_tables: Vec<String>,
    affected_defined_names: Vec<String>,
    visibility_dirty_rows: Vec<u32>,
    visibility_dirty_bands: Vec<(u32, u32)>,
    dirty_coords: Vec<CellCoord>,
    cross_sheet_dirty: Vec<(String, CellCoord)>,
    pivots_dirty: bool,
    executed_once: bool,
}

impl ShiftAxisState {
    fn new(axis: ShiftAxis, sheet: impl Into<String>, start: u32, delta: i32) -> Self {
        Self {
            axis,
            sheet: sheet.into(),
            start,
            delta,
            band: Band { axis, lines: None },
            record_changes: Vec::new(),
            override_changes: Vec::new(),
            comment_changes: Vec::new(),
            hyperlink_changes: Vec::new(),
            cross_sheet_formula_changes: Vec::new(),
            prev_spill_origins: None,
            next_spill_origins: None,
            prev_spill_targets: None,
            next_spill_targets: None,
            prev_axis_sizes: None,
            next_axis_sizes: None,
            prev_axis_size_bands: None,
            next_axis_size_bands: None,
            prev_axis_styles: None,
            next_axis_styles: None,
            prev_manual_hidden: None,
            next_manual_hidden: None,
            prev_manual_hidden_bands: None,
            next_manual_hidden_bands: None,
            prev_filter_hidden: None,
            next_filter_hidden: None,
            prev_outlines: None,
            next_outlines: None,
            prev_collapsed: None,
            next_collapsed: None,
            prev_merges: None,
            next_merges: None,
            sheet_table_changes: Vec::new(),
            prev_sheet_af: None,
            next_sheet_af: None,
            prev_sheet_sort: None,
            next_sheet_sort: None,
            sheet_cf_changes: Vec::new(),
            sheet_dv_changes: Vec::new(),
            prev_breaks: None,
            next_breaks: None,
            prev_drawings: None,
            next_drawings: None,
            sheet_camera_changes: Vec::new(),
            sheet_sparkline_changes: Vec::new(),
            prev_protected_ranges: None,
            next_protected_ranges: None,
            prev_freeze_panes: None,
            next_freeze_panes: None,
            prev_split_panes: None,
            next_split_panes: None,
            prev_defined_names: None,
            next_defined_names: None,
            prev_charts: None,
            next_charts: None,
            prev_pivot_tables: None,
            next_pivot_tables: None,
            prev_pivot_caches: None,
            next_pivot_caches: None,
            affected_tables: Vec::new(),
            affected_defined_names: Vec::new(),
            visibility_dirty_rows: Vec::new(),
            visibility_dirty_bands: Vec::new(),
            dirty_coords: Vec::new(),
            cross_sheet_dirty: Vec::new(),
            pivots_dirty: false,
            executed_once: false,
        }
    }

    fn ensure_allowed(&self, wb: &Workbook, sheet: &str) -> Result<(), GridError> {
        if self.band.lines.is_some() {
            wb.ensure_sheet_contents_unlocked(sheet)
        } else if self.delta > 0 {
            wb.ensure_sheet_permission(sheet, self.axis.insert_perm())
        } else if self.delta < 0 {
            wb.ensure_sheet_permission(sheet, self.axis.delete_perm())
        } else {
            Ok(())
        }
    }

    fn apply_replay(
        &mut self,
        wb: &mut Workbook,
        canonical: &str,
        forward: bool,
    ) -> Result<(), GridError> {
        {
            let ws = wb.sheet_mut(canonical)?;
            if forward {
                ws.set_records(
                    self.record_changes
                        .iter()
                        .map(|(coord, _, next_rec)| (*coord, next_rec.clone())),
                );
                for &(coord, _, next_ovr) in &self.override_changes {
                    ws.set_default_style_override(coord, next_ovr);
                }
                for &(coord, _, ref next_cmt) in &self.comment_changes {
                    ws.set_comment(coord, next_cmt.clone());
                }
                for &(coord, _, ref next_hl) in &self.hyperlink_changes {
                    ws.set_hyperlink(coord, next_hl.clone());
                }
                if let (Some(ref orig), Some(ref targ)) =
                    (&self.next_spill_origins, &self.next_spill_targets)
                {
                    ws.set_spill_state(orig.clone(), targ.clone());
                }
                match self.axis {
                    ShiftAxis::Row => {
                        if let Some(ref map) = self.next_axis_sizes {
                            ws.set_row_heights_map(map.clone());
                        }
                        if let Some(ref bands) = self.next_axis_size_bands {
                            ws.set_row_height_bands(bands.clone());
                        }
                        if let Some(ref map) = self.next_axis_styles {
                            ws.set_row_styles_map(map.clone());
                        }
                        if let Some(ref hbands) = self.next_manual_hidden_bands {
                            ws.set_manual_hidden_row_bands(hbands.clone());
                        }
                        if let (Some(ref man), Some(ref flt)) =
                            (&self.next_manual_hidden, &self.next_filter_hidden)
                        {
                            ws.restore_hidden_row_sets(man.clone(), flt.clone());
                        }
                        if let Some(ref map) = self.next_outlines {
                            ws.set_row_outline_levels(map.clone());
                        }
                        if let Some(ref set) = self.next_collapsed {
                            ws.set_collapsed_outline_rows(set.clone());
                        }
                        if let Some(ref brk) = self.next_breaks {
                            ws.set_manual_row_breaks(brk.clone());
                        }
                    }
                    ShiftAxis::Col => {
                        if let Some(ref map) = self.next_axis_sizes {
                            ws.set_col_widths_map(
                                map.iter().map(|(&k, &v)| (k as u16, v)).collect(),
                            );
                        }
                        if let Some(ref bands) = self.next_axis_size_bands {
                            ws.set_col_width_bands(bands.clone());
                        }
                        if let Some(ref map) = self.next_axis_styles {
                            ws.set_col_styles_map(
                                map.iter().map(|(&k, &v)| (k as u16, v)).collect(),
                            );
                        }
                        if let Some(ref hbands) = self.next_manual_hidden_bands {
                            ws.set_manual_hidden_col_bands(hbands.clone());
                        }
                        if let Some(ref set) = self.next_manual_hidden {
                            ws.restore_manual_hidden_cols(set.iter().map(|&c| c as u16).collect());
                        }
                        if let Some(ref flt) = self.next_filter_hidden {
                            ws.set_filter_hidden_rows(flt.clone());
                        }
                        if let Some(ref map) = self.next_outlines {
                            ws.set_col_outline_levels(
                                map.iter().map(|(&k, &v)| (k as u16, v)).collect(),
                            );
                        }
                        if let Some(ref set) = self.next_collapsed {
                            ws.set_collapsed_outline_cols(set.iter().map(|&c| c as u16).collect());
                        }
                        if let Some(ref brk) = self.next_breaks {
                            ws.set_manual_col_breaks(brk.iter().map(|&c| c as u16).collect());
                        }
                    }
                }
                if let Some(ref m) = self.next_merges {
                    ws.set_merged_ranges(m.clone());
                }
                if let Some(ref af) = self.next_sheet_af {
                    ws.set_auto_filter(af.clone());
                }
                if let Some(ref ss) = self.next_sheet_sort {
                    ws.set_sort_state(ss.clone());
                }
                if let Some(ref dr) = self.next_drawings {
                    ws.set_drawings(dr.clone());
                }
                if let Some(ref pr) = self.next_protected_ranges {
                    let prev_unlocked = ws.unlocked_range_titles().clone();
                    ws.set_protected_ranges(pr.clone());
                    let _ = ws.set_unlocked_range_titles(prev_unlocked);
                }
                if let Some((fr, fc)) = self.next_freeze_panes {
                    ws.set_freeze_panes(fr, fc)?;
                }
                if let Some((sr, sc)) = self.next_split_panes {
                    ws.set_split_panes(sr, sc)?;
                }
            } else {
                ws.set_records(
                    self.record_changes
                        .iter()
                        .map(|(coord, old_rec, _)| (*coord, old_rec.clone())),
                );
                for &(coord, old_ovr, _) in &self.override_changes {
                    ws.set_default_style_override(coord, old_ovr);
                }
                for &(coord, ref old_cmt, _) in &self.comment_changes {
                    ws.set_comment(coord, old_cmt.clone());
                }
                for &(coord, ref old_hl, _) in &self.hyperlink_changes {
                    ws.set_hyperlink(coord, old_hl.clone());
                }
                if let (Some(ref orig), Some(ref targ)) =
                    (&self.prev_spill_origins, &self.prev_spill_targets)
                {
                    ws.set_spill_state(orig.clone(), targ.clone());
                }
                match self.axis {
                    ShiftAxis::Row => {
                        if let Some(ref map) = self.prev_axis_sizes {
                            ws.set_row_heights_map(map.clone());
                        }
                        if let Some(ref bands) = self.prev_axis_size_bands {
                            ws.set_row_height_bands(bands.clone());
                        }
                        if let Some(ref map) = self.prev_axis_styles {
                            ws.set_row_styles_map(map.clone());
                        }
                        if let Some(ref hbands) = self.prev_manual_hidden_bands {
                            ws.set_manual_hidden_row_bands(hbands.clone());
                        }
                        if let (Some(ref man), Some(ref flt)) =
                            (&self.prev_manual_hidden, &self.prev_filter_hidden)
                        {
                            ws.restore_hidden_row_sets(man.clone(), flt.clone());
                        }
                        if let Some(ref map) = self.prev_outlines {
                            ws.set_row_outline_levels(map.clone());
                        }
                        if let Some(ref set) = self.prev_collapsed {
                            ws.set_collapsed_outline_rows(set.clone());
                        }
                        if let Some(ref brk) = self.prev_breaks {
                            ws.set_manual_row_breaks(brk.clone());
                        }
                    }
                    ShiftAxis::Col => {
                        if let Some(ref map) = self.prev_axis_sizes {
                            ws.set_col_widths_map(
                                map.iter().map(|(&k, &v)| (k as u16, v)).collect(),
                            );
                        }
                        if let Some(ref bands) = self.prev_axis_size_bands {
                            ws.set_col_width_bands(bands.clone());
                        }
                        if let Some(ref map) = self.prev_axis_styles {
                            ws.set_col_styles_map(
                                map.iter().map(|(&k, &v)| (k as u16, v)).collect(),
                            );
                        }
                        if let Some(ref hbands) = self.prev_manual_hidden_bands {
                            ws.set_manual_hidden_col_bands(hbands.clone());
                        }
                        if let Some(ref set) = self.prev_manual_hidden {
                            ws.restore_manual_hidden_cols(set.iter().map(|&c| c as u16).collect());
                        }
                        if let Some(ref flt) = self.prev_filter_hidden {
                            ws.set_filter_hidden_rows(flt.clone());
                        }
                        if let Some(ref map) = self.prev_outlines {
                            ws.set_col_outline_levels(
                                map.iter().map(|(&k, &v)| (k as u16, v)).collect(),
                            );
                        }
                        if let Some(ref set) = self.prev_collapsed {
                            ws.set_collapsed_outline_cols(set.iter().map(|&c| c as u16).collect());
                        }
                        if let Some(ref brk) = self.prev_breaks {
                            ws.set_manual_col_breaks(brk.iter().map(|&c| c as u16).collect());
                        }
                    }
                }
                if let Some(ref m) = self.prev_merges {
                    ws.set_merged_ranges(m.clone());
                }
                if let Some(ref af) = self.prev_sheet_af {
                    ws.set_auto_filter(af.clone());
                }
                if let Some(ref ss) = self.prev_sheet_sort {
                    ws.set_sort_state(ss.clone());
                }
                if let Some(ref dr) = self.prev_drawings {
                    ws.set_drawings(dr.clone());
                }
                if let Some(ref pr) = self.prev_protected_ranges {
                    let prev_unlocked = ws.unlocked_range_titles().clone();
                    ws.set_protected_ranges(pr.clone());
                    let _ = ws.set_unlocked_range_titles(prev_unlocked);
                }
                if let Some((fr, fc)) = self.prev_freeze_panes {
                    ws.set_freeze_panes(fr, fc)?;
                }
                if let Some((sr, sc)) = self.prev_split_panes {
                    ws.set_split_panes(sr, sc)?;
                }
            }
            ws.recompute_outline_visibility();
        }

        for (sname, coord, old_rec, new_rec) in &self.cross_sheet_formula_changes {
            let rec = if forward { new_rec } else { old_rec };
            wb.sheet_mut(sname)?.set_record(*coord, rec.clone());
        }
        for (sname, prev, next) in &self.sheet_table_changes {
            let tbls = if forward { next } else { prev };
            wb.sheet_mut(sname)?.set_tables(tbls.clone());
        }
        for (sname, prev, next) in &self.sheet_cf_changes {
            let rules = if forward { next } else { prev };
            wb.sheet_mut(sname)?.set_cf_rules(rules.clone());
        }
        for (sname, prev, next) in &self.sheet_dv_changes {
            let rules = if forward { next } else { prev };
            wb.sheet_mut(sname)?.set_validation_rules(rules.clone());
        }
        for (sname, prev, next) in &self.sheet_sparkline_changes {
            let groups = if forward { next } else { prev };
            wb.sheet_mut(sname)?.set_sparkline_groups(groups.clone());
        }
        for (sname, prev, next) in &self.sheet_camera_changes {
            let drawings = if forward { next } else { prev };
            wb.sheet_mut(sname)?.set_drawings(drawings.clone());
        }
        if let (Some(ref prev_dn), Some(ref next_dn)) =
            (&self.prev_defined_names, &self.next_defined_names)
        {
            *wb.defined_names_mut() = if forward {
                next_dn.clone()
            } else {
                prev_dn.clone()
            };
        }
        if let (Some(ref prev_ch), Some(ref next_ch)) = (&self.prev_charts, &self.next_charts) {
            *wb.charts_mut() = if forward {
                next_ch.clone()
            } else {
                prev_ch.clone()
            };
        }
        if let (Some(ref prev_pt), Some(ref next_pt)) =
            (&self.prev_pivot_tables, &self.next_pivot_tables)
        {
            *wb.pivot_tables_mut() = if forward {
                next_pt.clone()
            } else {
                prev_pt.clone()
            };
        }
        if let (Some(ref prev_pc), Some(ref next_pc)) =
            (&self.prev_pivot_caches, &self.next_pivot_caches)
        {
            *wb.pivot_caches_mut() = if forward {
                next_pc.clone()
            } else {
                prev_pc.clone()
            };
        }

        self.mark_dirty_and_eval(wb, canonical, forward)
    }

    fn mark_dirty_and_eval(
        &mut self,
        wb: &mut Workbook,
        canonical: &str,
        forward: bool,
    ) -> Result<(), GridError> {
        for dname in &self.affected_defined_names {
            wb.formula_state_mut().mark_defined_name_dirty(dname);
        }
        for tname in &self.affected_tables {
            wb.formula_state_mut().mark_table_dirty(tname);
        }
        if self.pivots_dirty {
            wb.formula_state_mut().mark_pivots_dirty();
        }
        for &coord in &self.dirty_coords {
            wb.mark_cell_dirty(canonical, coord);
        }
        for &(ref sname, coord) in &self.cross_sheet_dirty {
            wb.mark_cell_dirty(sname, coord);
        }
        if self.axis == ShiftAxis::Row {
            if !self.visibility_dirty_rows.is_empty() {
                wb.mark_row_visibility_dirty(canonical, &self.visibility_dirty_rows);
            }
            for &(r0, r1) in &self.visibility_dirty_bands {
                wb.mark_row_visibility_range_dirty(canonical, r0, r1);
            }
        }
        // Recompute dirty formula cells BEFORE re-evaluating AutoFilter predicates!
        wb.eval_if_auto();
        let changed_filter = wb.recompute_sheet_filter_hidden_rows(canonical)?;
        // Excel does not filter again here: new blank rows stay visible and undo gives back exactly
        // the rows that were visible before.
        let now = wb.sheet(canonical)?.filter_hidden_rows().clone();
        let mut hidden = now.clone();
        if !forward {
            if let Some(prev) = &self.prev_filter_hidden {
                hidden = prev.clone();
            }
        } else if self.axis == ShiftAxis::Row && self.delta > 0 && self.band.lines.is_none() {
            let new_rows = self.start..self.start.saturating_add(self.delta as u32);
            hidden.retain(|r| !new_rows.contains(r));
        }
        if hidden != now {
            let changed: Vec<u32> = now.symmetric_difference(&hidden).copied().collect();
            wb.sheet_mut(canonical)?.set_filter_hidden_rows(hidden);
            wb.mark_row_visibility_dirty(canonical, &changed);
            wb.eval_if_auto();
        }
        if forward {
            self.next_filter_hidden = Some(wb.sheet(canonical)?.filter_hidden_rows().clone());
        }
        if !changed_filter.is_empty() {
            wb.eval_if_auto();
        }
        Ok(())
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        self.ensure_allowed(wb, &canonical)?;
        if self.delta == 0 {
            self.executed_once = true;
            return Ok(());
        }
        if self.executed_once {
            return self.apply_replay(wb, &canonical, true);
        }
        if self.delta < 0 && (self.start as i64 + self.delta as i64) < 0 {
            return Err(GridError::InvalidDataTool(format!(
                "{} shift underflows index 0",
                if self.axis == ShiftAxis::Row {
                    "row"
                } else {
                    "col"
                }
            )));
        }

        let axis = self.axis;
        let start = self.start;
        let delta = self.delta;
        let del_start = (delta < 0).then(|| (start as i64 + delta as i64) as u32);
        let keep_cut = del_start.unwrap_or(start);
        let max_extent = axis.max_extent();
        let band = self.band;
        let whole = band.lines.is_none();
        let scope = ShiftScope {
            del_start,
            band: band.lines,
        };
        // Cells that go to another place; those of the deleted part are not among them.
        let moves = |c: CellCoord| axis.coord_idx(c) >= start && band.holds(c);
        // Something that reaches the shifted cells but does not lie wholly in their columns.
        let torn = |rect: (CellCoord, CellCoord)| {
            band.touches(rect) && !band.holds_rect(rect) && axis.coord_idx(rect.1) >= keep_cut
        };
        let (min_row, min_col) = match axis {
            ShiftAxis::Row => (Some(start), None),
            ShiftAxis::Col => (None, Some(start as u16)),
        };

        let mut src_records: Vec<(CellCoord, CellRecord)> = Vec::new();
        let mut src_overrides: Vec<CellCoord> = Vec::new();
        let mut src_comments: Vec<(CellCoord, CellComment)> = Vec::new();
        let mut src_hyperlinks: Vec<(CellCoord, CellHyperlink)> = Vec::new();
        let mut del_zone_coords: BTreeSet<CellCoord> = BTreeSet::new();
        let mut prefix_formula_updates: Vec<(CellCoord, CellRecord)> = Vec::new();
        let mut straddling_or_deleted_spills: Vec<(CellCoord, u32, u16)> = Vec::new();
        let mut shifted_spills: Vec<(CellCoord, u32, u16)> = Vec::new();
        let prev_hidden_snapshot: HashSet<u32>;
        let prev_hidden_bands_snapshot: Vec<(u32, u32)>;
        let prev_spill_origins: HashMap<CellCoord, (u32, u16)>;
        let prev_spill_targets: HashMap<CellCoord, CellCoord>;
        let mut next_drawings_opt: Option<Vec<DrawingObject>> = None;
        let mut next_pr_opt: Option<Vec<ProtectedRange>> = None;
        let mut next_freeze_opt: Option<(u32, u16)> = None;
        let mut next_split_opt: Option<(u32, u16)> = None;

        let mut new_cells: Vec<(CellCoord, u32)> = Vec::new();
        let mut next_merges: Vec<(CellCoord, CellCoord)> = Vec::new();
        let mut next_tables: Vec<Option<ExcelTable>> = Vec::new();
        let mut next_af: Option<AutoFilterState> = None;
        let mut next_sort: Option<SortSpec> = None;

        // 1. Validate everything read-only BEFORE mutating ANY state.
        {
            let ws = wb.sheet(&canonical)?;
            prev_hidden_snapshot = ws.hidden_rows().clone();
            prev_hidden_bands_snapshot = ws.manual_hidden_row_bands().to_vec();
            prev_spill_origins = ws.spill_origins().clone();
            prev_spill_targets = ws.spill_targets().clone();

            for &m in ws.merged_ranges() {
                if !band.touches(m) {
                    next_merges.push(m);
                    continue;
                }
                // Excel takes a merged cell apart when only a part of it is shifted.
                if torn(m) {
                    continue;
                }
                if let Some(m) = stretch_rect(m, axis, start, delta, del_start)? {
                    if m.0 != m.1 {
                        next_merges.push(m);
                    }
                }
            }
            for tbl in ws.tables() {
                if !band.touches(tbl.range) {
                    next_tables.push(Some(tbl.clone()));
                    continue;
                }
                if torn(tbl.range) {
                    return Err(GridError::InvalidDataTool(
                        "This operation is not allowed. It would shift cells in a table on your worksheet."
                            .to_string(),
                    ));
                }
                next_tables.push(stretch_table(tbl, axis, start, delta, del_start)?);
            }
            if let Some(af) = ws.auto_filter() {
                let (head, foot) = (af.range.0.row, af.range.1.row);
                let grows = axis == ShiftAxis::Row && delta > 0 && head < start && start <= foot;
                next_af = if band.holds_rect(af.range) || (grows && band.touches(af.range)) {
                    stretch_filter(af, axis, start, delta, del_start)?
                } else {
                    Some(af.clone())
                };
            }
            if let Some(ss) = ws.sort_state() {
                next_sort = if band.holds_rect(ss.range) {
                    stretch_sort(ss, axis, start, delta, del_start)?
                } else {
                    Some(ss.clone())
                };
            }
            for pt in wb.pivot_tables() {
                if pt.sheet.eq_ignore_ascii_case(&canonical) {
                    let rect = pt
                        .occupied_bounds
                        .or(pt.location_bounds)
                        .unwrap_or((pt.top_left, pt.top_left));
                    if !band.touches(rect) {
                        continue;
                    }
                    if torn(rect) {
                        return Err(GridError::InvalidDataTool(
                            "We can't make this change because it would move part of a PivotTable."
                                .to_string(),
                        ));
                    }
                    guard_rect_on_axis(rect, axis, start, delta, del_start, "a PivotTable", false)?;
                    if axis.coord_idx(pt.top_left) >= start {
                        let _ = axis.shift_val(axis.coord_idx(pt.top_left), delta)?;
                        for &k in pt.cell_entries.keys() {
                            if axis.coord_idx(k) >= start {
                                let _ = axis.shift_val(axis.coord_idx(k), delta)?;
                            }
                        }
                    }
                }
            }

            // Validate spill ranges on canonical sheet
            for (&origin, &(rows, cols)) in &prev_spill_origins {
                let sp_lo = axis.coord_idx(origin);
                let sp_len = match axis {
                    ShiftAxis::Row => rows,
                    ShiftAxis::Col => cols as u32,
                }
                .max(1);
                let sp_hi = sp_lo + sp_len - 1;
                let rect = (
                    origin,
                    CellCoord {
                        row: origin.row + rows.max(1) - 1,
                        col: origin.col + cols.max(1) - 1,
                    },
                );
                if !band.touches(rect) {
                    continue;
                }
                let is_block = (rows, cols) != (1, 1)
                    && ws
                        .get_record(origin)
                        .is_some_and(|rec| rec.array.get().is_some());
                if is_block {
                    let cut = if delta > 0 {
                        sp_lo < start && start <= sp_hi
                    } else {
                        sp_lo < start && sp_hi >= keep_cut && !(sp_lo >= keep_cut && sp_hi < start)
                    };
                    if cut || torn(rect) {
                        return Err(GridError::InvalidDataTool(
                            crate::grid::PART_OF_ARRAY.to_string(),
                        ));
                    }
                }
                if sp_lo >= start && band.holds_rect(rect) {
                    let _ = axis.shift_val(sp_hi, delta)?;
                    shifted_spills.push((origin, rows, cols));
                } else if sp_hi >= keep_cut {
                    straddling_or_deleted_spills.push((origin, rows, cols));
                }
            }

            // Collect deleted-zone coords and source coords to shift
            let (r0_del, c0_del, r1_del, c1_del) = match (axis, del_start) {
                (ShiftAxis::Row, Some(ds)) if ds < start => (ds, 0, start - 1, crate::MAX_COLS - 1),
                (ShiftAxis::Col, Some(ds)) if ds < start => {
                    (0, ds as u16, crate::MAX_ROWS - 1, (start - 1) as u16)
                }
                _ => (1, 1, 0, 0),
            };
            let (r0_del, c0_del, r1_del, c1_del) = match (axis, band.lines) {
                (ShiftAxis::Row, Some((lo, hi))) => (r0_del, lo as u16, r1_del, hi as u16),
                (ShiftAxis::Col, Some((lo, hi))) => (lo, c0_del, hi, c1_del),
                _ => (r0_del, c0_del, r1_del, c1_del),
            };
            if r0_del <= r1_del && c0_del <= c1_del {
                let _ = ws.visit_range_records(r0_del, r1_del, c0_del, c1_del, |coord, _| {
                    del_zone_coords.insert(coord);
                    ControlFlow::<()>::Continue(())
                });
                for coord in ws.iter_default_style_overrides(r0_del, c0_del, r1_del, c1_del) {
                    del_zone_coords.insert(coord);
                }
                for &coord in ws.comments().keys() {
                    let a = axis.coord_idx(coord);
                    if a >= keep_cut && a < start && band.holds(coord) {
                        del_zone_coords.insert(coord);
                    }
                }
                for &coord in ws.hyperlinks().keys() {
                    let a = axis.coord_idx(coord);
                    if a >= keep_cut && a < start && band.holds(coord) {
                        del_zone_coords.insert(coord);
                    }
                }
            }

            if keep_cut > 0 || !whole {
                let (pr0, pc0, pr1, pc1) = match axis {
                    _ if !whole => (0, 0, crate::MAX_ROWS - 1, crate::MAX_COLS - 1),
                    ShiftAxis::Row => (0, 0, keep_cut - 1, crate::MAX_COLS - 1),
                    ShiftAxis::Col => (0, 0, crate::MAX_ROWS - 1, (keep_cut - 1) as u16),
                };
                let _ = ws.visit_range_records(pr0, pr1, pc0, pc1, |coord, rec| {
                    if axis.coord_idx(coord) >= keep_cut && band.holds(coord) {
                        return ControlFlow::<()>::Continue(());
                    }
                    if let Some(ref f) = rec.formula {
                        let shifted = shift_formula_structural(
                            f, &canonical, &canonical, min_row, min_col, delta, scope,
                        );
                        if &shifted != f {
                            let mut next_rec = rec.clone();
                            next_rec.formula = Some(shifted);
                            prefix_formula_updates.push((coord, next_rec));
                        }
                    }
                    ControlFlow::<()>::Continue(())
                });
            }

            let (sr0, sc0, sr1, sc1) = match axis {
                ShiftAxis::Row => (start, 0, crate::MAX_ROWS - 1, crate::MAX_COLS - 1),
                ShiftAxis::Col => (0, start as u16, crate::MAX_ROWS - 1, crate::MAX_COLS - 1),
            };
            let (sr0, sc0, sr1, sc1) = match (axis, band.lines) {
                (ShiftAxis::Row, Some((lo, hi))) => (sr0, lo as u16, sr1, hi as u16),
                (ShiftAxis::Col, Some((lo, hi))) => (lo, sc0, hi, sc1),
                _ => (sr0, sc0, sr1, sc1),
            };
            // New cells look like the ones above them (to the left of them).
            if !whole && delta > 0 && start > 0 {
                let (r0, c0, r1, c1) = match axis {
                    ShiftAxis::Row => (start - 1, sc0, start - 1, sc1),
                    ShiftAxis::Col => (sr0, (start - 1) as u16, sr1, (start - 1) as u16),
                };
                let _ = ws.visit_range_records(r0, r1, c0, c1, |coord, rec| {
                    if rec.style_id != 0 {
                        for i in start..start + delta as u32 {
                            new_cells.push((axis.with_coord_idx(coord, i), rec.style_id));
                        }
                    }
                    ControlFlow::<()>::Continue(())
                });
            }
            let _ = ws.visit_range_records(sr0, sr1, sc0, sc1, |coord, rec| {
                src_records.push((coord, rec.clone()));
                ControlFlow::<()>::Continue(())
            });
            for coord in ws.iter_default_style_overrides(sr0, sc0, sr1, sc1) {
                src_overrides.push(coord);
            }
            for (&coord, cmt) in ws.comments() {
                if moves(coord) {
                    src_comments.push((coord, cmt.clone()));
                }
            }
            for (&coord, hl) in ws.hyperlinks() {
                if moves(coord) {
                    src_hyperlinks.push((coord, hl.clone()));
                }
            }

            // Bounds checks for cells, heights/widths, styles, hidden sets, outlines, breaks, bands, sparklines, drawings, freeze
            for &(c, _) in &src_records {
                let _ = axis.shift_val(axis.coord_idx(c), delta)?;
            }
            for &c in &src_overrides {
                let _ = axis.shift_val(axis.coord_idx(c), delta)?;
            }
            for &(c, _) in &src_comments {
                let _ = axis.shift_val(axis.coord_idx(c), delta)?;
            }
            for &(c, _) in &src_hyperlinks {
                let _ = axis.shift_val(axis.coord_idx(c), delta)?;
            }
            let check_u32_keys = |keys: Vec<u32>| -> Result<(), GridError> {
                for k in keys {
                    if k >= start {
                        let _ = axis.shift_val(k, delta)?;
                    }
                }
                Ok(())
            };
            match axis {
                _ if !whole => {}
                ShiftAxis::Row => {
                    check_u32_keys(ws.row_heights().keys().copied().collect())?;
                    check_u32_keys(ws.row_styles().keys().copied().collect())?;
                    check_u32_keys(ws.manual_hidden_rows().iter().copied().collect())?;
                    check_u32_keys(ws.filter_hidden_rows().iter().copied().collect())?;
                    check_u32_keys(ws.row_outline_levels().keys().copied().collect())?;
                    check_u32_keys(ws.collapsed_outline_rows().iter().copied().collect())?;
                    check_u32_keys(ws.manual_row_breaks().iter().copied().collect())?;
                    let _ = shift_axis_band_intervals(
                        ws.row_height_bands(),
                        axis,
                        start,
                        delta,
                        del_start,
                    )?;
                    let _ = shift_hidden_band_intervals(
                        ws.manual_hidden_row_bands(),
                        axis,
                        start,
                        delta,
                        del_start,
                    )?;
                }
                ShiftAxis::Col => {
                    check_u32_keys(ws.col_widths().keys().map(|&c| c as u32).collect())?;
                    check_u32_keys(ws.col_styles().keys().map(|&c| c as u32).collect())?;
                    check_u32_keys(ws.manual_hidden_cols().iter().map(|&c| c as u32).collect())?;
                    check_u32_keys(ws.col_outline_levels().keys().map(|&c| c as u32).collect())?;
                    check_u32_keys(
                        ws.collapsed_outline_cols()
                            .iter()
                            .map(|&c| c as u32)
                            .collect(),
                    )?;
                    check_u32_keys(ws.manual_col_breaks().iter().map(|&c| c as u32).collect())?;
                    let _ = shift_axis_band_intervals(
                        ws.col_width_bands(),
                        axis,
                        start,
                        delta,
                        del_start,
                    )?;
                    let _ = shift_hidden_band_intervals(
                        ws.manual_hidden_col_bands(),
                        axis,
                        start,
                        delta,
                        del_start,
                    )?;
                }
            }
            for grp in ws.sparkline_groups() {
                for item in &grp.items {
                    let li = axis.coord_idx(item.location);
                    if moves(item.location) {
                        let _ = axis.shift_val(li, delta)?;
                    }
                }
            }
            if !ws.drawings().is_empty() {
                let mut next_dr = Vec::with_capacity(ws.drawings().len());
                for d in ws.drawings() {
                    let shifted = if band.holds_drawing(d) {
                        let shifted = shift_drawing_on_axis(d, axis, start, delta, del_start)?;
                        // Deleting cells never takes a picture away.
                        shifted.or_else(|| (!whole).then(|| d.clone()))
                    } else {
                        Some(d.clone())
                    };
                    if let Some(mut shifted) = shifted {
                        if let DrawingKind::CameraPicture { formula, .. } = &mut shifted.kind {
                            *formula = shift_expr_preserving_eq(
                                formula, &canonical, &canonical, axis, start, delta, scope,
                            );
                        }
                        next_dr.push(shifted);
                    }
                }
                if next_dr.as_slice() != ws.drawings() {
                    next_drawings_opt = Some(next_dr);
                }
            }
            if !ws.protected_ranges().is_empty() {
                let mut next_prs = Vec::with_capacity(ws.protected_ranges().len());
                for pr in ws.protected_ranges() {
                    let shifted_sq = band.shift_sqref(&pr.sqref, start, delta, del_start)?;
                    if shifted_sq.is_empty() {
                        continue;
                    }
                    let mut npr = pr.clone();
                    npr.sqref = normalize_sqref(shifted_sq)?;
                    next_prs.push(npr);
                }
                if next_prs.as_slice() != ws.protected_ranges() {
                    next_pr_opt = Some(next_prs);
                }
            }
            let shift_pane_coord = |cur: u32| -> u32 {
                if cur == 0 || !whole {
                    return cur;
                }
                if delta > 0 {
                    if start < cur {
                        (cur as i64 + delta as i64).min(max_extent as i64 - 1) as u32
                    } else {
                        cur
                    }
                } else if let Some(ds) = del_start {
                    let overlap = start.min(cur).saturating_sub(ds.min(cur));
                    cur.saturating_sub(overlap)
                } else {
                    cur
                }
            };
            let (fr, fc) = ws.freeze_panes();
            let cur_freeze = match axis {
                ShiftAxis::Row => fr,
                ShiftAxis::Col => fc as u32,
            };
            let new_freeze = shift_pane_coord(cur_freeze);
            if new_freeze != cur_freeze {
                next_freeze_opt = Some(match axis {
                    ShiftAxis::Row => (new_freeze, fc),
                    ShiftAxis::Col => (fr, new_freeze as u16),
                });
            }
            let (sr, sc) = ws.split_panes();
            let cur_split = match axis {
                ShiftAxis::Row => sr,
                ShiftAxis::Col => sc as u32,
            };
            let new_split = shift_pane_coord(cur_split);
            if new_split != cur_split {
                next_split_opt = Some(match axis {
                    ShiftAxis::Row => (new_split, sc),
                    ShiftAxis::Col => (sr, new_split as u16),
                });
            }
        }

        // 2. Build all_touched BEFORE mutating any cell or detaching spills so Undo snapshots stay exact!
        let mut all_touched: BTreeSet<CellCoord> = del_zone_coords.clone();
        for &(origin, rows, cols) in &straddling_or_deleted_spills {
            if (rows as u64) * (cols as u64) <= 262_144 {
                for dr in 0..rows {
                    for dc in 0..cols {
                        if let Some(c) = origin
                            .row
                            .checked_add(dr)
                            .and_then(|r| origin.col.checked_add(dc).map(|col| (r, col)))
                            .and_then(|(r, col)| CellCoord::new(r, col).ok())
                        {
                            all_touched.insert(c);
                        }
                    }
                }
            } else {
                for (&g, &owner) in &prev_spill_targets {
                    if owner == origin {
                        all_touched.insert(g);
                    }
                }
                all_touched.insert(origin);
            }
        }
        for &(c, _) in &prefix_formula_updates {
            all_touched.insert(c);
        }
        all_touched.extend(new_cells.iter().map(|&(c, _)| c));
        for &(c, _) in &src_records {
            all_touched.insert(c);
            let dc = axis.shift_val(axis.coord_idx(c), delta)?;
            all_touched.insert(axis.with_coord_idx(c, dc));
        }
        for &c in &src_overrides {
            all_touched.insert(c);
            let dc = axis.shift_val(axis.coord_idx(c), delta)?;
            all_touched.insert(axis.with_coord_idx(c, dc));
        }
        for &(c, _) in &src_comments {
            all_touched.insert(c);
            let dc = axis.shift_val(axis.coord_idx(c), delta)?;
            all_touched.insert(axis.with_coord_idx(c, dc));
        }
        for &(c, _) in &src_hyperlinks {
            all_touched.insert(c);
            let dc = axis.shift_val(axis.coord_idx(c), delta)?;
            all_touched.insert(axis.with_coord_idx(c, dc));
        }

        let mut rec_changes = Vec::new();
        let mut ovr_changes = Vec::new();
        let mut cmt_changes = Vec::new();
        let mut hl_changes = Vec::new();
        let mut dirty_coords: BTreeSet<CellCoord> = all_touched.iter().copied().collect();
        let mut vis_dirty_rows = Vec::new();
        let mut vis_dirty_bands = Vec::new();

        // 3. Apply canonical worksheet mutations atomically.
        {
            let ws = wb.sheet_mut(&canonical)?;
            let mut before_recs: HashMap<CellCoord, Option<CellRecord>> = HashMap::new();
            let mut before_ovrs: HashMap<CellCoord, bool> = HashMap::new();
            let mut before_cmts: HashMap<CellCoord, Option<CellComment>> = HashMap::new();
            let mut before_hls: HashMap<CellCoord, Option<CellHyperlink>> = HashMap::new();
            for &c in &all_touched {
                before_recs.insert(c, ws.get_record(c).cloned());
                before_ovrs.insert(c, ws.has_default_style_override(c));
                before_cmts.insert(c, ws.get_comment(c).cloned());
                before_hls.insert(c, ws.get_hyperlink(c).cloned());
            }

            // Build next spill maps BEFORE moving records; detach straddling/deleted ghosts first.
            let mut next_spill_origins: HashMap<CellCoord, (u32, u16)> = HashMap::new();
            let mut next_spill_targets: HashMap<CellCoord, CellCoord> = HashMap::new();
            let mut detached_origins: HashSet<CellCoord> = HashSet::new();
            for (origin, _rows, _cols) in &straddling_or_deleted_spills {
                detached_origins.insert(*origin);
                if axis.coord_idx(*origin) < keep_cut || !band.holds(*origin) {
                    dirty_coords.insert(*origin);
                }
            }
            for (&g, &owner) in &prev_spill_targets {
                if detached_origins.contains(&owner) {
                    if let Some(rec) = ws.get_record(g) {
                        if rec.formula.is_none() {
                            let sid = rec.style_id;
                            let cleared = (sid != 0).then(|| CellRecord::empty_with_style(sid));
                            ws.set_record(g, cleared);
                        }
                    }
                    continue;
                }
                let shifted_owner = if moves(owner) {
                    axis.with_coord_idx(owner, axis.shift_val(axis.coord_idx(owner), delta)?)
                } else {
                    owner
                };
                let shifted_ghost = if moves(g) {
                    axis.with_coord_idx(g, axis.shift_val(axis.coord_idx(g), delta)?)
                } else {
                    g
                };
                next_spill_targets.insert(shifted_ghost, shifted_owner);
            }
            for (&origin, &(rows, cols)) in &prev_spill_origins {
                if detached_origins.contains(&origin) {
                    continue;
                }
                let shifted_origin = if moves(origin) {
                    axis.with_coord_idx(origin, axis.shift_val(axis.coord_idx(origin), delta)?)
                } else {
                    origin
                };
                next_spill_origins.insert(shifted_origin, (rows, cols));
            }
            ws.set_spill_state(next_spill_origins.clone(), next_spill_targets.clone());
            self.prev_spill_origins = Some(prev_spill_origins);
            self.next_spill_origins = Some(next_spill_origins);
            self.prev_spill_targets = Some(prev_spill_targets.clone());
            self.next_spill_targets = Some(next_spill_targets);

            // Clear deleted zone & moving source positions
            ws.set_records(
                del_zone_coords
                    .iter()
                    .copied()
                    .chain(src_records.iter().map(|&(c, _)| c))
                    .map(|c| (c, None)),
            );
            for &c in &del_zone_coords {
                ws.set_default_style_override(c, false);
                ws.set_comment(c, None);
                ws.set_hyperlink(c, None);
            }
            for &c in &src_overrides {
                ws.set_default_style_override(c, false);
            }
            for &(c, _) in &src_comments {
                ws.set_comment(c, None);
            }
            for &(c, _) in &src_hyperlinks {
                ws.set_hyperlink(c, None);
            }

            // Place updated prefix records & shifted moved items
            for (c, rec) in prefix_formula_updates {
                ws.set_record(c, Some(rec));
            }
            for (c, mut rec) in src_records {
                if (detached_origins.contains(&c)
                    || prev_spill_targets
                        .get(&c)
                        .is_some_and(|o| detached_origins.contains(o)))
                    && rec.formula.is_none()
                {
                    let sid = rec.style_id;
                    if sid == 0 {
                        continue;
                    }
                    rec = CellRecord::empty_with_style(sid);
                }
                let dst = axis.with_coord_idx(c, axis.shift_val(axis.coord_idx(c), delta)?);
                if let Some(ref f) = rec.formula {
                    rec.formula = Some(shift_formula_structural(
                        f, &canonical, &canonical, min_row, min_col, delta, scope,
                    ));
                }
                ws.set_record(dst, Some(rec));
            }
            for (c, sid) in new_cells {
                ws.set_cell_style(c, sid);
            }
            for c in src_overrides {
                let dst = axis.with_coord_idx(c, axis.shift_val(axis.coord_idx(c), delta)?);
                ws.set_default_style_override(dst, true);
            }
            for (c, cmt) in src_comments {
                let dst = axis.with_coord_idx(c, axis.shift_val(axis.coord_idx(c), delta)?);
                ws.set_comment(dst, Some(cmt));
            }
            for (c, hl) in src_hyperlinks {
                let dst = axis.with_coord_idx(c, axis.shift_val(axis.coord_idx(c), delta)?);
                ws.set_hyperlink(dst, Some(hl));
            }

            for &c in &all_touched {
                let old_rec = before_recs.get(&c).cloned().flatten();
                let new_rec = ws.get_record(c).cloned();
                if old_rec != new_rec {
                    rec_changes.push((c, old_rec, new_rec));
                }
                let old_ovr = *before_ovrs.get(&c).unwrap_or(&false);
                let new_ovr = ws.has_default_style_override(c);
                if old_ovr != new_ovr {
                    ovr_changes.push((c, old_ovr, new_ovr));
                }
                let old_cmt = before_cmts.get(&c).cloned().flatten();
                let new_cmt = ws.get_comment(c).cloned();
                if old_cmt != new_cmt {
                    cmt_changes.push((c, old_cmt, new_cmt));
                }
                let old_hl = before_hls.get(&c).cloned().flatten();
                let new_hl = ws.get_hyperlink(c).cloned();
                if old_hl != new_hl {
                    hl_changes.push((c, old_hl, new_hl));
                }
            }

            let remap_idx = |i: u32| -> Result<Option<u32>, GridError> {
                if i >= start {
                    Ok(Some(axis.shift_val(i, delta)?))
                } else if del_start.is_some_and(|ds| i >= ds) {
                    Ok(None)
                } else {
                    Ok(Some(i))
                }
            };
            let remap_u32_map = |src: &HashMap<u32, u8>| -> Result<HashMap<u32, u8>, GridError> {
                let mut out = HashMap::with_capacity(src.len());
                for (&k, &v) in src {
                    if let Some(nk) = remap_idx(k)? {
                        out.insert(nk, v);
                    }
                }
                Ok(out)
            };
            let remap_u32_set = |src: &HashSet<u32>| -> Result<HashSet<u32>, GridError> {
                let mut out = HashSet::with_capacity(src.len());
                for &k in src {
                    if let Some(nk) = remap_idx(k)? {
                        out.insert(nk);
                    }
                }
                Ok(out)
            };

            match axis {
                _ if !whole => {}
                ShiftAxis::Row => {
                    let prev_sizes: HashMap<u32, f64> = ws.row_heights().clone();
                    let mut next_sizes = HashMap::new();
                    for (&r, &h) in &prev_sizes {
                        if let Some(nr) = remap_idx(r)? {
                            next_sizes.insert(nr, h);
                        }
                    }
                    ws.set_row_heights_map(next_sizes.clone());
                    self.prev_axis_sizes = Some(prev_sizes);
                    self.next_axis_sizes = Some(next_sizes);

                    let prev_bands = ws.row_height_bands().to_vec();
                    let next_bands =
                        shift_axis_band_intervals(&prev_bands, axis, start, delta, del_start)?;
                    ws.set_row_height_bands(next_bands.clone());
                    self.prev_axis_size_bands = Some(prev_bands);
                    self.next_axis_size_bands = Some(next_bands);

                    let prev_styles: HashMap<u32, u32> = ws.row_styles().clone();
                    let mut next_styles = HashMap::new();
                    for (&r, &s) in &prev_styles {
                        if let Some(nr) = remap_idx(r)? {
                            next_styles.insert(nr, s);
                        }
                    }
                    ws.set_row_styles_map(next_styles.clone());
                    self.prev_axis_styles = Some(prev_styles);
                    self.next_axis_styles = Some(next_styles);

                    let prev_mh = ws.manual_hidden_rows().clone();
                    let next_mh = remap_u32_set(&prev_mh)?;
                    let prev_mh_bands = ws.manual_hidden_row_bands().to_vec();
                    let next_mh_bands =
                        shift_hidden_band_intervals(&prev_mh_bands, axis, start, delta, del_start)?;
                    let prev_fh = ws.filter_hidden_rows().clone();
                    let next_fh = remap_u32_set(&prev_fh)?;
                    ws.set_manual_hidden_row_bands(next_mh_bands.clone());
                    ws.restore_hidden_row_sets(next_mh.clone(), next_fh.clone());
                    self.prev_manual_hidden = Some(prev_mh);
                    self.next_manual_hidden = Some(next_mh);
                    self.prev_manual_hidden_bands = Some(prev_mh_bands);
                    self.next_manual_hidden_bands = Some(next_mh_bands);
                    self.prev_filter_hidden = Some(prev_fh);
                    self.next_filter_hidden = Some(next_fh);

                    let prev_out = ws.row_outline_levels().clone();
                    let mut next_out = remap_u32_map(&prev_out)?;
                    if delta > 0 && start > 0 {
                        let before_lvl = prev_out.get(&(start - 1)).copied().unwrap_or(0);
                        let after_lvl = prev_out.get(&start).copied().unwrap_or(0);
                        let inherited = before_lvl.min(after_lvl);
                        if inherited > 0 {
                            let end_ins =
                                (start as u64 + delta as u64).min(max_extent as u64) as u32;
                            for r in start..end_ins {
                                next_out.insert(r, inherited);
                            }
                        }
                    }
                    ws.set_row_outline_levels(next_out.clone());
                    self.prev_outlines = Some(prev_out);
                    self.next_outlines = Some(next_out);

                    let prev_col = ws.collapsed_outline_rows().clone();
                    let next_col = remap_u32_set(&prev_col)?;
                    ws.set_collapsed_outline_rows(next_col.clone());
                    self.prev_collapsed = Some(prev_col);
                    self.next_collapsed = Some(next_col);

                    let prev_brk = ws.manual_row_breaks().clone();
                    if !prev_brk.is_empty() {
                        let mut next_brk = BTreeSet::new();
                        for &r in &prev_brk {
                            if let Some(nr) = remap_idx(r)? {
                                if nr >= 1 {
                                    next_brk.insert(nr);
                                }
                            }
                        }
                        ws.set_manual_row_breaks(next_brk.clone());
                        self.prev_breaks = Some(prev_brk);
                        self.next_breaks = Some(next_brk);
                    }
                }
                ShiftAxis::Col => {
                    let prev_sizes: HashMap<u32, f64> = ws
                        .col_widths()
                        .iter()
                        .map(|(&c, &w)| (c as u32, w))
                        .collect();
                    let mut next_sizes = HashMap::new();
                    for (&c, &w) in &prev_sizes {
                        if let Some(nc) = remap_idx(c)? {
                            next_sizes.insert(nc, w);
                        }
                    }
                    ws.set_col_widths_map(
                        next_sizes.iter().map(|(&k, &v)| (k as u16, v)).collect(),
                    );
                    self.prev_axis_sizes = Some(prev_sizes);
                    self.next_axis_sizes = Some(next_sizes);

                    let prev_bands = ws.col_width_bands().to_vec();
                    let next_bands =
                        shift_axis_band_intervals(&prev_bands, axis, start, delta, del_start)?;
                    ws.set_col_width_bands(next_bands.clone());
                    self.prev_axis_size_bands = Some(prev_bands);
                    self.next_axis_size_bands = Some(next_bands);

                    let prev_styles: HashMap<u32, u32> = ws
                        .col_styles()
                        .iter()
                        .map(|(&c, &s)| (c as u32, s))
                        .collect();
                    let mut next_styles = HashMap::new();
                    for (&c, &s) in &prev_styles {
                        if let Some(nc) = remap_idx(c)? {
                            next_styles.insert(nc, s);
                        }
                    }
                    ws.set_col_styles_map(
                        next_styles.iter().map(|(&k, &v)| (k as u16, v)).collect(),
                    );
                    self.prev_axis_styles = Some(prev_styles);
                    self.next_axis_styles = Some(next_styles);

                    let prev_mh: HashSet<u32> =
                        ws.manual_hidden_cols().iter().map(|&c| c as u32).collect();
                    let next_mh = remap_u32_set(&prev_mh)?;
                    let prev_mh_bands = ws.manual_hidden_col_bands().to_vec();
                    let next_mh_bands =
                        shift_hidden_band_intervals(&prev_mh_bands, axis, start, delta, del_start)?;
                    ws.set_manual_hidden_col_bands(next_mh_bands.clone());
                    ws.restore_manual_hidden_cols(next_mh.iter().map(|&c| c as u16).collect());
                    self.prev_manual_hidden = Some(prev_mh);
                    self.next_manual_hidden = Some(next_mh);
                    self.prev_manual_hidden_bands = Some(prev_mh_bands);
                    self.next_manual_hidden_bands = Some(next_mh_bands);
                    let prev_fh = ws.filter_hidden_rows().clone();
                    self.prev_filter_hidden = Some(prev_fh.clone());
                    self.next_filter_hidden = Some(prev_fh);

                    let prev_out: HashMap<u32, u8> = ws
                        .col_outline_levels()
                        .iter()
                        .map(|(&c, &v)| (c as u32, v))
                        .collect();
                    let mut next_out = remap_u32_map(&prev_out)?;
                    if delta > 0 && start > 0 {
                        let before_lvl = prev_out.get(&(start - 1)).copied().unwrap_or(0);
                        let after_lvl = prev_out.get(&start).copied().unwrap_or(0);
                        let inherited = before_lvl.min(after_lvl);
                        if inherited > 0 {
                            let end_ins =
                                (start as u64 + delta as u64).min(max_extent as u64) as u32;
                            for c in start..end_ins {
                                next_out.insert(c, inherited);
                            }
                        }
                    }
                    ws.set_col_outline_levels(
                        next_out.iter().map(|(&k, &v)| (k as u16, v)).collect(),
                    );
                    self.prev_outlines = Some(prev_out);
                    self.next_outlines = Some(next_out);

                    let prev_col: HashSet<u32> = ws
                        .collapsed_outline_cols()
                        .iter()
                        .map(|&c| c as u32)
                        .collect();
                    let next_col = remap_u32_set(&prev_col)?;
                    ws.set_collapsed_outline_cols(next_col.iter().map(|&c| c as u16).collect());
                    self.prev_collapsed = Some(prev_col);
                    self.next_collapsed = Some(next_col);

                    let prev_brk: BTreeSet<u32> =
                        ws.manual_col_breaks().iter().map(|&c| c as u32).collect();
                    if !prev_brk.is_empty() {
                        let mut next_brk = BTreeSet::new();
                        for &c in &prev_brk {
                            if let Some(nc) = remap_idx(c)? {
                                if nc >= 1 {
                                    next_brk.insert(nc);
                                }
                            }
                        }
                        ws.set_manual_col_breaks(next_brk.iter().map(|&c| c as u16).collect());
                        self.prev_breaks = Some(prev_brk);
                        self.next_breaks = Some(next_brk);
                    }
                }
            }

            // Merges
            let prev_merges = ws.merged_ranges().to_vec();
            if next_merges != prev_merges {
                ws.set_merged_ranges(next_merges.clone());
                self.prev_merges = Some(prev_merges);
                self.next_merges = Some(next_merges);
            }

            // AutoFilter
            let prev_af = ws.auto_filter().cloned();
            if next_af != prev_af {
                ws.set_auto_filter(next_af.clone());
                self.prev_sheet_af = Some(prev_af);
                self.next_sheet_af = Some(next_af);
            }

            // Sheet SortState
            let prev_ss = ws.sort_state().cloned();
            if next_sort != prev_ss {
                ws.set_sort_state(next_sort.clone());
                self.prev_sheet_sort = Some(prev_ss);
                self.next_sheet_sort = Some(next_sort);
            }

            if let Some(next_dr) = next_drawings_opt {
                self.prev_drawings = Some(ws.drawings().to_vec());
                self.next_drawings = Some(next_dr.clone());
                ws.set_drawings(next_dr);
            }
            if let Some(next_pr) = next_pr_opt {
                self.prev_protected_ranges = Some(ws.protected_ranges().to_vec());
                self.next_protected_ranges = Some(next_pr.clone());
                let prev_unlocked = ws.unlocked_range_titles().clone();
                ws.set_protected_ranges(next_pr);
                let _ = ws.set_unlocked_range_titles(prev_unlocked);
            }
            if let Some((nfr, nfc)) = next_freeze_opt {
                let prev = ws.set_freeze_panes(nfr, nfc)?;
                self.prev_freeze_panes = Some(prev);
                self.next_freeze_panes = Some((nfr, nfc));
            }
            if let Some((nsr, nsc)) = next_split_opt {
                let prev = ws.set_split_panes(nsr, nsc)?;
                self.prev_split_panes = Some(prev);
                self.next_split_panes = Some((nsr, nsc));
            }

            ws.recompute_outline_visibility();
            if axis == ShiftAxis::Row {
                let (changed_pts, changed_bands) = ws.effective_row_visibility_diff(
                    &prev_hidden_snapshot,
                    &prev_hidden_bands_snapshot,
                );
                vis_dirty_rows = changed_pts;
                vis_dirty_bands = changed_bands;
            }
        }

        // 4. Tables, CF, DV, Sparklines, Cross-sheet formulas across ALL sheets!
        let mut cross_changes: Vec<(String, CellCoord, Option<CellRecord>, Option<CellRecord>)> =
            Vec::new();
        let mut cross_dirty: Vec<(String, CellCoord)> = Vec::new();
        let mut table_changes: Vec<(String, Vec<ExcelTable>, Vec<ExcelTable>)> = Vec::new();
        let mut tbl_dirty_names: Vec<String> = Vec::new();
        let mut cf_changes: Vec<(
            String,
            Vec<ConditionalFormatRule>,
            Vec<ConditionalFormatRule>,
        )> = Vec::new();
        let mut dv_changes: Vec<(String, Vec<ValidationRule>, Vec<ValidationRule>)> = Vec::new();
        let mut spark_changes: Vec<(String, Vec<SparklineGroup>, Vec<SparklineGroup>)> = Vec::new();
        let mut cam_changes: Vec<(String, Vec<DrawingObject>, Vec<DrawingObject>)> = Vec::new();

        for ws in wb.sheets_mut() {
            let sname = ws.name().to_string();
            let is_target_sheet = sname.eq_ignore_ascii_case(&canonical);

            // Cross-sheet formula cells
            if !is_target_sheet {
                let mut sheet_updates: Vec<(CellCoord, CellRecord, CellRecord)> = Vec::new();
                let _ = ws.visit_range_records(
                    0,
                    crate::MAX_ROWS - 1,
                    0,
                    crate::MAX_COLS - 1,
                    |coord, rec| {
                        if let Some(ref f) = rec.formula {
                            let shifted = shift_formula_structural(
                                f, &sname, &canonical, min_row, min_col, delta, scope,
                            );
                            if &shifted != f {
                                let mut next_rec = rec.clone();
                                next_rec.formula = Some(shifted);
                                sheet_updates.push((coord, rec.clone(), next_rec));
                            }
                        }
                        ControlFlow::<()>::Continue(())
                    },
                );
                for (coord, old_rec, new_rec) in sheet_updates {
                    ws.set_record(coord, Some(new_rec.clone()));
                    cross_changes.push((sname.clone(), coord, Some(old_rec), Some(new_rec)));
                    cross_dirty.push((sname.clone(), coord));
                }
            }

            // Excel Tables
            let prev_tbls = ws.tables().to_vec();
            let mut next_tbls = prev_tbls.clone();
            if is_target_sheet {
                for (tbl, next) in prev_tbls.iter().zip(&next_tables) {
                    if next.is_none() {
                        tbl_dirty_names.push(tbl.name.clone());
                    }
                }
                next_tbls = std::mem::take(&mut next_tables)
                    .into_iter()
                    .flatten()
                    .collect();
            }
            for tbl in next_tbls.iter_mut() {
                let mut col_changed = false;
                for col in &mut tbl.columns {
                    if let Some(ref cf) = col.calculated_column_formula {
                        let shifted = shift_expr_preserving_eq(
                            cf, &sname, &canonical, axis, start, delta, scope,
                        );
                        if &shifted != cf {
                            col.calculated_column_formula = Some(shifted);
                            col_changed = true;
                        }
                    }
                    if let Some(ref tf) = col.totals_formula {
                        let shifted = shift_expr_preserving_eq(
                            tf, &sname, &canonical, axis, start, delta, scope,
                        );
                        if &shifted != tf {
                            col.totals_formula = Some(shifted);
                            col_changed = true;
                        }
                    }
                }
                if (col_changed || (is_target_sheet && !prev_tbls.contains(tbl)))
                    && !tbl_dirty_names.contains(&tbl.name)
                {
                    tbl_dirty_names.push(tbl.name.clone());
                }
            }
            if next_tbls != prev_tbls {
                ws.set_tables(next_tbls.clone());
                table_changes.push((sname.clone(), prev_tbls, next_tbls));
            }

            // Conditional Formatting (unconditional structural formula rewrite + sqref shift on target)
            let prev_cf = ws.cf_rules().to_vec();
            if !prev_cf.is_empty() {
                let mut next_cf = Vec::with_capacity(prev_cf.len());
                for rule in &prev_cf {
                    let mut next_rule = rule.clone();
                    if is_target_sheet {
                        let shifted_sqref =
                            band.shift_sqref(&rule.sqref, start, delta, del_start)?;
                        if shifted_sqref.is_empty() {
                            continue;
                        }
                        next_rule.sqref = normalize_sqref(shifted_sqref)?;
                    }
                    shift_rule_formulas_structural(
                        &mut next_rule.kind,
                        &sname,
                        &canonical,
                        min_row,
                        min_col,
                        delta,
                        scope,
                    );
                    next_cf.push(next_rule);
                }
                if next_cf != prev_cf {
                    ws.set_cf_rules(next_cf.clone());
                    cf_changes.push((sname.clone(), prev_cf, next_cf));
                }
            }

            // Data Validation (unconditional structural formula rewrite + sqref shift on target)
            let prev_dv = ws.validation_rules().to_vec();
            if !prev_dv.is_empty() {
                let mut next_dv = Vec::with_capacity(prev_dv.len());
                for rule in &prev_dv {
                    let mut next_rule = rule.clone();
                    if is_target_sheet {
                        let shifted_sqref =
                            band.shift_sqref(&rule.sqref, start, delta, del_start)?;
                        if shifted_sqref.is_empty() {
                            continue;
                        }
                        next_rule.sqref = normalize_sqref(shifted_sqref)?;
                    }
                    next_rule.shift_structural_formulas(
                        &sname, &canonical, min_row, min_col, delta, scope,
                    );
                    next_dv.push(next_rule);
                }
                if next_dv != prev_dv {
                    ws.set_validation_rules(next_dv.clone());
                    dv_changes.push((sname.clone(), prev_dv, next_dv));
                }
            }

            // Sparklines (locations on target sheet + data/date formulas across all sheets)
            let prev_sp = ws.sparkline_groups().to_vec();
            if !prev_sp.is_empty() {
                let mut next_sp = Vec::with_capacity(prev_sp.len());
                for grp in &prev_sp {
                    let mut ngrp = grp.clone();
                    if let Some(ref mut df) = ngrp.date_formula {
                        *df = shift_expr_preserving_eq(
                            df, &sname, &canonical, axis, start, delta, scope,
                        );
                    }
                    let mut next_items = Vec::with_capacity(ngrp.items.len());
                    for mut item in ngrp.items {
                        if is_target_sheet {
                            let li = axis.coord_idx(item.location);
                            if !band.holds(item.location) {
                                // stays
                            } else if li >= start {
                                item.location =
                                    axis.with_coord_idx(item.location, axis.shift_val(li, delta)?);
                            } else if del_start.is_some_and(|ds| li >= ds) {
                                continue;
                            }
                        }
                        item.data_formula = shift_expr_preserving_eq(
                            &item.data_formula,
                            &sname,
                            &canonical,
                            axis,
                            start,
                            delta,
                            scope,
                        );
                        next_items.push(item);
                    }
                    if !next_items.is_empty() {
                        ngrp.items = next_items;
                        next_sp.push(ngrp);
                    }
                }
                if next_sp != prev_sp {
                    ws.set_sparkline_groups(next_sp.clone());
                    spark_changes.push((sname.clone(), prev_sp, next_sp));
                }
            }

            if !is_target_sheet {
                let prev_dr = ws.drawings().to_vec();
                if prev_dr
                    .iter()
                    .any(|d| matches!(d.kind, DrawingKind::CameraPicture { .. }))
                {
                    let mut next_dr = prev_dr.clone();
                    for d in &mut next_dr {
                        if let DrawingKind::CameraPicture { formula, .. } = &mut d.kind {
                            *formula = shift_expr_preserving_eq(
                                formula, &sname, &canonical, axis, start, delta, scope,
                            );
                        }
                    }
                    if next_dr != prev_dr {
                        ws.set_drawings(next_dr.clone());
                        cam_changes.push((sname, prev_dr, next_dr));
                    }
                }
            }
        }
        self.sheet_camera_changes = cam_changes;

        // 5. Workbook-level DefinedNames, Charts, PivotTables & PivotCaches
        let prev_dn = wb.defined_names().to_vec();
        let mut next_dn = prev_dn.clone();
        let mut dirty_names = Vec::new();
        for dn in &mut next_dn {
            let fsheet = dn.scope.as_deref().unwrap_or("");
            let shifted = shift_expr_preserving_eq(
                &dn.formula_or_ref,
                fsheet,
                &canonical,
                axis,
                start,
                delta,
                scope,
            );
            if shifted != dn.formula_or_ref {
                dn.formula_or_ref = shifted;
                dirty_names.push(dn.name.clone());
            }
        }
        if next_dn != prev_dn {
            *wb.defined_names_mut() = next_dn.clone();
            self.prev_defined_names = Some(prev_dn);
            self.next_defined_names = Some(next_dn);
            self.affected_defined_names = dirty_names;
        }

        let prev_ch = wb.charts().to_vec();
        let mut next_ch = prev_ch.clone();
        for ch in &mut next_ch {
            let csheet = ch.sheet.as_str();
            if let Some(ref mut tf) = ch.title_formula {
                *tf = shift_expr_preserving_eq(tf, csheet, &canonical, axis, start, delta, scope);
            }
            if let Some(ref mut sr) = ch.source_range {
                *sr = shift_expr_preserving_eq(sr, csheet, &canonical, axis, start, delta, scope);
            }
            for ser in &mut ch.series {
                if let Some(ref mut nf) = ser.name_formula {
                    *nf =
                        shift_expr_preserving_eq(nf, csheet, &canonical, axis, start, delta, scope);
                }
                if let Some(ref mut cf) = ser.categories_formula {
                    *cf =
                        shift_expr_preserving_eq(cf, csheet, &canonical, axis, start, delta, scope);
                }
                if !ser.values_formula.is_empty() {
                    ser.values_formula = shift_expr_preserving_eq(
                        &ser.values_formula,
                        csheet,
                        &canonical,
                        axis,
                        start,
                        delta,
                        scope,
                    );
                }
            }
        }
        if next_ch != prev_ch {
            *wb.charts_mut() = next_ch.clone();
            self.prev_charts = Some(prev_ch);
            self.next_charts = Some(next_ch);
        }

        let prev_pt = wb.pivot_tables().to_vec();
        let mut next_pt = prev_pt.clone();
        for pt in &mut next_pt {
            if pt.sheet.eq_ignore_ascii_case(&canonical) {
                let ta = axis.coord_idx(pt.top_left);
                if moves(pt.top_left) {
                    pt.top_left = axis.with_coord_idx(pt.top_left, axis.shift_val(ta, delta)?);
                    if let Some(ref mut lb) = pt.location_bounds {
                        let _ = shift_rect_if_ge(lb, axis, start, delta, false)?;
                    }
                    if let Some(ref mut ob) = pt.occupied_bounds {
                        let _ = shift_rect_if_ge(ob, axis, start, delta, false)?;
                    }
                    let mut next_entries = HashMap::with_capacity(pt.cell_entries.len());
                    for (k, v) in pt.cell_entries.drain() {
                        let ka = axis.coord_idx(k);
                        let nk = if ka >= start {
                            axis.with_coord_idx(k, axis.shift_val(ka, delta)?)
                        } else {
                            k
                        };
                        next_entries.insert(nk, v);
                    }
                    pt.cell_entries = next_entries;
                }
            }
        }
        if next_pt != prev_pt {
            *wb.pivot_tables_mut() = next_pt.clone();
            self.prev_pivot_tables = Some(prev_pt);
            self.next_pivot_tables = Some(next_pt);
            self.pivots_dirty = true;
        }

        let prev_pc = wb.pivot_caches().to_vec();
        let mut next_pc = prev_pc.clone();
        for pc in &mut next_pc {
            if pc.source_sheet.eq_ignore_ascii_case(&canonical) {
                if let Some((c_tl, c_br)) = pc.source_range.filter(|&r| band.holds_rect(r)) {
                    let shifted =
                        shift_sqref_axis(&[(c_tl, c_br)], axis, start, delta, del_start, true)?;
                    pc.source_range = shifted.into_iter().next();
                }
            }
        }
        if next_pc != prev_pc {
            *wb.pivot_caches_mut() = next_pc.clone();
            self.prev_pivot_caches = Some(prev_pc);
            self.next_pivot_caches = Some(next_pc);
            self.pivots_dirty = true;
        }

        self.record_changes = rec_changes;
        self.override_changes = ovr_changes;
        self.comment_changes = cmt_changes;
        self.hyperlink_changes = hl_changes;
        self.cross_sheet_formula_changes = cross_changes;
        self.cross_sheet_dirty = cross_dirty;
        self.sheet_table_changes = table_changes;
        self.affected_tables = tbl_dirty_names;
        self.sheet_cf_changes = cf_changes;
        self.sheet_dv_changes = dv_changes;
        self.sheet_sparkline_changes = spark_changes;
        self.visibility_dirty_rows = vis_dirty_rows;
        self.visibility_dirty_bands = vis_dirty_bands;
        self.dirty_coords = dirty_coords.into_iter().collect();

        self.mark_dirty_and_eval(wb, &canonical, true)?;
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once || self.delta == 0 {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        self.ensure_allowed(wb, &canonical)?;
        self.apply_replay(wb, &canonical, false)
    }
}

/// Inserts or deletes a block of cells; the cells below it or to the right of it make room or
/// close up.
#[derive(Debug, Clone)]
pub struct ShiftCellsCommand {
    inner: ShiftAxisState,
    tl: CellCoord,
    br: CellCoord,
}

impl ShiftCellsCommand {
    /// `down`: cells move down/up, otherwise right/left.
    pub fn new(
        sheet: impl Into<String>,
        tl: CellCoord,
        br: CellCoord,
        insert: bool,
        down: bool,
    ) -> Self {
        let axis = if down { ShiftAxis::Row } else { ShiftAxis::Col };
        let (lo, hi) = (axis.coord_idx(tl), axis.coord_idx(br));
        let size = (hi - lo + 1) as i32;
        let (start, delta) = if insert { (lo, size) } else { (hi + 1, -size) };
        let mut inner = ShiftAxisState::new(axis, sheet, start, delta);
        inner.band.lines = Some((axis.cross_idx(tl), axis.cross_idx(br)));
        Self { inner, tl, br }
    }
}

impl Command for ShiftCellsCommand {
    fn label(&self) -> &str {
        if self.inner.delta > 0 {
            "Insert Cells"
        } else {
            "Delete Cells"
        }
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        self.inner.execute(wb)
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        self.inner.undo(wb)
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.inner.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.inner.sheet.clone());
        let range = format!("{}:{}", self.tl.to_a1(), self.br.to_a1());
        let text = format!("{} {range}", self.label());
        vec![MacroAction::new(
            MacroActionKind::ShiftCells {
                sheet: canonical.clone(),
                range: range.clone(),
                insert: self.inner.delta > 0,
                down: self.inner.axis == ShiftAxis::Row,
            },
            Some(canonical),
            Some(range),
            text,
        )]
    }
}

/// Atomically shifts all sheet rows `>= start_row` by `delta` rows (`>0` down, `<0` up).
#[derive(Debug, Clone)]
pub struct ShiftRowsBelowCommand {
    inner: ShiftAxisState,
}

impl ShiftRowsBelowCommand {
    pub fn new(sheet: impl Into<String>, start_row: u32, delta: i32) -> Self {
        Self {
            inner: ShiftAxisState::new(ShiftAxis::Row, sheet, start_row, delta),
        }
    }
}

impl Command for ShiftRowsBelowCommand {
    fn label(&self) -> &str {
        "Shift Rows"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        self.inner.execute(wb)
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        self.inner.undo(wb)
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.inner.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.inner.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::ShiftRowsBelow {
                sheet: canonical.clone(),
                start_row: self.inner.start,
                delta: self.inner.delta,
            },
            Some(canonical),
            None,
            format!(
                "Shift Rows >= {} by {}",
                self.inner.start + 1,
                self.inner.delta
            ),
        )]
    }
}

/// Atomically shifts all sheet columns `>= start_col` by `delta` columns (`>0` right, `<0` left).
#[derive(Debug, Clone)]
pub struct ShiftColsRightCommand {
    inner: ShiftAxisState,
}

impl ShiftColsRightCommand {
    pub fn new(sheet: impl Into<String>, start_col: u16, delta: i32) -> Self {
        Self {
            inner: ShiftAxisState::new(ShiftAxis::Col, sheet, start_col as u32, delta),
        }
    }
}

impl Command for ShiftColsRightCommand {
    fn label(&self) -> &str {
        "Shift Columns"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        self.inner.execute(wb)
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        self.inner.undo(wb)
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.inner.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.inner.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::ShiftColsRight {
                sheet: canonical.clone(),
                start_col: self.inner.start as u16,
                delta: self.inner.delta,
            },
            Some(canonical),
            None,
            format!(
                "Shift Cols >= {} by {}",
                self.inner.start + 1,
                self.inner.delta
            ),
        )]
    }
}

#[cfg(test)]
mod structural_shift_tests {
    use super::*;
    use crate::commands::cf::AddCfRuleCommand;
    use crate::commands::data_tools::{
        GroupOutlineCommand, SetValidationCommand, ToggleOutlineGroupCommand,
    };
    use crate::commands::filter_sort::{ApplyColumnFilterCommand, ToggleAutoFilterCommand};
    use crate::commands::page_protect::SetProtectedRangesCommand;
    use crate::commands::CommandHistory;
    use crate::grid::cf::CfRuleKind;
    use crate::grid::drawing::{DrawingKind, ShapePreset};
    use crate::grid::filter_sort::{FilterColumnRule, SortKey, SortOn, SortOrder};
    use crate::grid::pivot::PivotCacheField;
    use crate::grid::sparkline::{SparklineItem, SparklineType};
    use crate::grid::style::DxfStyle;
    use crate::grid::validation::ValidationType;
    use crate::grid::{CalcMode, CellValue};

    #[test]
    fn shift_rows_and_cols_update_formulas_merges_and_undo() {
        let mut wb = Workbook::new();
        let mut history = CommandHistory::new();

        wb.set_cell_input("Sheet1", 0, 0, "10").unwrap();
        wb.set_cell_input("Sheet1", 2, 0, "20").unwrap();
        wb.set_cell_input("Sheet1", 3, 0, "30").unwrap();
        wb.set_cell_input("Sheet1", 0, 2, "=SUM(A3:A4)").unwrap();

        history
            .execute(
                Box::new(ShiftRowsBelowCommand::new("Sheet1", 2, 1)),
                &mut wb,
            )
            .unwrap();
        assert_eq!(wb.get_cell_raw("Sheet1", 0, 2).unwrap(), "=SUM(A4:A5)");
        assert_eq!(wb.get_cell_display("Sheet1", 0, 2).unwrap(), "50");

        history.undo(&mut wb).unwrap();
        assert_eq!(wb.get_cell_raw("Sheet1", 0, 2).unwrap(), "=SUM(A3:A4)");
        assert_eq!(wb.get_cell_display("Sheet1", 0, 2).unwrap(), "50");

        wb.set_cell_input("Sheet1", 1, 0, "=A3+C1").unwrap();
        history
            .execute(
                Box::new(ShiftColsRightCommand::new("Sheet1", 2, 1)),
                &mut wb,
            )
            .unwrap();
        assert_eq!(wb.get_cell_raw("Sheet1", 1, 0).unwrap(), "=A3+D1");
        assert_eq!(wb.get_cell_display("Sheet1", 1, 0).unwrap(), "70");

        history
            .execute(
                Box::new(ShiftColsRightCommand::new("Sheet1", 3, -1)),
                &mut wb,
            )
            .unwrap();
        assert_eq!(wb.get_cell_raw("Sheet1", 1, 0).unwrap(), "=A3+C1");
        assert_eq!(wb.get_cell_display("Sheet1", 1, 0).unwrap(), "70");

        history.undo(&mut wb).unwrap();
        assert_eq!(wb.get_cell_raw("Sheet1", 1, 0).unwrap(), "=A3+D1");
    }

    #[test]
    fn shift_delete_produces_ref_and_shrinks_ranges_both_axes() {
        let mut wb = Workbook::new();
        let mut hist = CommandHistory::new();
        wb.add_sheet_direct("Other").unwrap();
        wb.set_cell_input("Sheet1", 0, 0, "1").unwrap();
        wb.set_cell_input("Sheet1", 2, 0, "2").unwrap(); // A3
        wb.set_cell_input("Sheet1", 3, 0, "3").unwrap(); // A4
        wb.set_cell_input("Sheet1", 4, 0, "4").unwrap(); // A5
        wb.set_cell_input("Sheet1", 0, 1, "=A3").unwrap();
        wb.set_cell_input("Sheet1", 0, 2, "=SUM(A3:A4)").unwrap();
        wb.set_cell_input("Sheet1", 0, 3, "=SUM(A1:A5)").unwrap();
        wb.set_cell_input("Sheet1", 0, 4, "=SUM(A3:A5)").unwrap();
        wb.set_cell_input("Other", 0, 0, "=Sheet1!A3+SUM(Sheet1!A1:A5)+A3")
            .unwrap();

        // Delete row 3 (start_row=4, delta=-2 => del rows 2..4 (1-based A3:A4))
        hist.execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 4, -2)),
            &mut wb,
        )
        .unwrap();
        assert_eq!(wb.get_cell_raw("Sheet1", 0, 1).unwrap(), "=#REF!");
        assert_eq!(wb.get_cell_raw("Sheet1", 0, 2).unwrap(), "=SUM(#REF!)");
        assert_eq!(wb.get_cell_raw("Sheet1", 0, 3).unwrap(), "=SUM(A1:A3)");
        assert_eq!(wb.get_cell_raw("Sheet1", 0, 4).unwrap(), "=SUM(A3:A3)");
        assert_eq!(
            wb.get_cell_raw("Other", 0, 0).unwrap(),
            "=#REF!+SUM(Sheet1!A1:A3)+A3"
        );

        assert!(hist.undo(&mut wb).unwrap());
        assert_eq!(wb.get_cell_raw("Sheet1", 0, 1).unwrap(), "=A3");
        assert_eq!(wb.get_cell_raw("Sheet1", 0, 2).unwrap(), "=SUM(A3:A4)");
        assert_eq!(
            wb.get_cell_raw("Other", 0, 0).unwrap(),
            "=Sheet1!A3+SUM(Sheet1!A1:A5)+A3"
        );

        // Column delete: delete col D (start_col=4, delta=-1 => del col index 3)
        wb.set_cell_input("Sheet1", 1, 0, "=D1+SUM(D1:D2)+SUM(B1:E1)")
            .unwrap();
        hist.execute(
            Box::new(ShiftColsRightCommand::new("Sheet1", 4, -1)),
            &mut wb,
        )
        .unwrap();
        assert_eq!(
            wb.get_cell_raw("Sheet1", 1, 0).unwrap(),
            "=#REF!+SUM(#REF!)+SUM(B1:D1)"
        );
    }

    #[test]
    fn shift_updates_names_charts_sparklines_drawings_pivots_freeze_and_protected() {
        let mut wb = Workbook::new();
        let mut hist = CommandHistory::new();
        wb.add_sheet_direct("Summary").unwrap();
        wb.set_cell_input("Sheet1", 4, 1, "10").unwrap();
        wb.set_cell_input("Sheet1", 5, 1, "20").unwrap();
        wb.set_cell_input("Sheet1", 0, 0, "Hdr").unwrap();
        wb.set_cell_input("Sheet1", 1, 0, "A").unwrap();
        wb.set_cell_input("Sheet1", 1, 1, "5").unwrap();

        wb.defined_names_mut().push(DefinedName {
            name: "_xlnm.Print_Area".to_string(),
            scope: Some("Sheet1".to_string()),
            formula_or_ref: "Sheet1!$B$5:$B$6".to_string(),
            comment: String::new(),
            hidden: false,
        });
        wb.defined_names_mut().push(DefinedName {
            name: "GlobalRange".to_string(),
            scope: None,
            formula_or_ref: "=Sheet1!$B$5:$C$8".to_string(),
            comment: String::new(),
            hidden: false,
        });

        let mut chart = ChartSpec::new("Summary", crate::grid::ChartType::ColumnClustered);
        chart.id = 1;
        chart.title_formula = Some("Sheet1!$B$5".to_string());
        chart.source_range = Some("Sheet1!$B$5:$B$6".to_string());
        chart.series.push(crate::grid::ChartSeries {
            name_formula: Some("Sheet1!$B$5".to_string()),
            categories_formula: Some("Sheet1!$A$5:$A$6".to_string()),
            values_formula: "Sheet1!$B$5:$B$6".to_string(),
            ..Default::default()
        });
        wb.charts_mut().push(chart);

        wb.sheet_mut("Sheet1")
            .unwrap()
            .set_freeze_panes(3, 2)
            .unwrap();
        wb.sheet_mut("Sheet1")
            .unwrap()
            .set_sparkline_groups(vec![SparklineGroup::new(
                vec![SparklineItem {
                    location: CellCoord::new(6, 4).unwrap(),
                    data_formula: "B5:B6".to_string(),
                }],
                SparklineType::Line,
            )]);
        wb.sheet_mut("Sheet1")
            .unwrap()
            .set_drawings(vec![DrawingObject {
                source: None,
                id: 1,
                name: "Box".to_string(),
                anchor: AnchorKind::TwoCell {
                    from: AnchorPoint {
                        col: 1,
                        col_off_emu: 0,
                        row: 5,
                        row_off_emu: 0,
                    },
                    to: AnchorPoint {
                        col: 3,
                        col_off_emu: 0,
                        row: 8,
                        row_off_emu: 0,
                    },
                    edit_as: AnchorPlacement::MoveAndSize,
                },
                z_order: 1,
                rotation_deg: 0.0,
                hidden: false,
                locked: true,
                kind: DrawingKind::Shape {
                    preset: ShapePreset::Rect,
                    text: String::new(),
                    style: Default::default(),
                },
            }]);

        let mut cache = PivotCache::new_range(
            1,
            "Sheet1",
            CellCoord::new(4, 1).unwrap(),
            CellCoord::new(6, 2).unwrap(),
        );
        cache.fields.push(PivotCacheField::new("K"));
        wb.pivot_caches_mut().push(cache);
        let mut pt = PivotTable::new(1, "Pivot1", 1, "Sheet1", CellCoord::new(10, 0).unwrap());
        pt.location_bounds = Some((
            CellCoord::new(10, 0).unwrap(),
            CellCoord::new(12, 2).unwrap(),
        ));
        pt.occupied_bounds = Some((
            CellCoord::new(9, 0).unwrap(),
            CellCoord::new(12, 2).unwrap(),
        ));
        wb.pivot_tables_mut().push(pt);

        hist.execute(
            Box::new(SetProtectedRangesCommand::new(
                "Sheet1",
                vec![ProtectedRange {
                    title: "Editable".to_string(),
                    sqref: vec![(CellCoord::new(5, 0).unwrap(), CellCoord::new(7, 2).unwrap())],
                    password_verifier: None,
                    security_descriptor: None,
                }],
            )),
            &mut wb,
        )
        .unwrap();

        // Guard: shifting inside occupied PivotTable rejects cleanly
        assert!(matches!(
            hist.execute(
                Box::new(ShiftRowsBelowCommand::new("Sheet1", 11, 1)),
                &mut wb
            ),
            Err(GridError::InvalidDataTool(_))
        ));

        // Insert 2 rows at row 2 (shifts rows >= 2 down by +2; freeze_panes 3 -> 5!)
        hist.execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 2, 2)),
            &mut wb,
        )
        .unwrap();
        assert_eq!(wb.defined_names()[0].formula_or_ref, "Sheet1!$B$7:$B$8");
        assert_eq!(wb.defined_names()[1].formula_or_ref, "=Sheet1!$B$7:$C$10");
        assert_eq!(wb.charts()[0].series[0].values_formula, "Sheet1!$B$7:$B$8");
        assert_eq!(
            wb.charts()[0].series[0].categories_formula.as_deref(),
            Some("Sheet1!$A$7:$A$8")
        );
        assert_eq!(wb.charts()[0].title_formula.as_deref(), Some("Sheet1!$B$7"));
        assert_eq!(wb.sheet("Sheet1").unwrap().freeze_panes(), (5, 2));
        let sg = &wb.sheet("Sheet1").unwrap().sparkline_groups()[0];
        assert_eq!(sg.items[0].location, CellCoord::new(8, 4).unwrap());
        assert_eq!(sg.items[0].data_formula, "B7:B8");
        if let AnchorKind::TwoCell { from, to, .. } =
            &wb.sheet("Sheet1").unwrap().drawings()[0].anchor
        {
            assert_eq!(from.row, 7);
            assert_eq!(to.row, 10);
        } else {
            panic!("expected TwoCell anchor");
        }
        assert_eq!(
            wb.pivot_tables()[0].top_left,
            CellCoord::new(12, 0).unwrap()
        );
        assert_eq!(
            wb.pivot_caches()[0].source_range,
            Some((CellCoord::new(6, 1).unwrap(), CellCoord::new(8, 2).unwrap()))
        );
        assert_eq!(
            wb.sheet("Sheet1").unwrap().protected_ranges()[0].sqref,
            vec![(CellCoord::new(7, 0).unwrap(), CellCoord::new(9, 2).unwrap())]
        );

        assert!(hist.undo(&mut wb).unwrap());
        assert_eq!(wb.defined_names()[0].formula_or_ref, "Sheet1!$B$5:$B$6");
        assert_eq!(wb.charts()[0].series[0].values_formula, "Sheet1!$B$5:$B$6");
        assert_eq!(wb.sheet("Sheet1").unwrap().freeze_panes(), (3, 2));
        assert_eq!(
            wb.pivot_tables()[0].top_left,
            CellCoord::new(10, 0).unwrap()
        );
    }

    #[test]
    fn spill_straddle_and_shift_preserve_manual_mode_undo() {
        let mut wb = Workbook::new();
        let mut hist = CommandHistory::new();
        wb.set_cell_input("Sheet1", 1, 0, "=SEQUENCE(3)").unwrap();
        assert_eq!(
            wb.get_cell_value("Sheet1", 3, 0).unwrap(),
            CellValue::Number(3.0)
        );

        // Switch to Manual calc mode and insert row inside the spill at row 2
        wb.set_calc_mode(CalcMode::Manual);
        hist.execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 2, 1)),
            &mut wb,
        )
        .unwrap();
        assert!(hist.undo(&mut wb).unwrap());
        assert_eq!(
            wb.get_cell_value("Sheet1", 1, 0).unwrap(),
            CellValue::Number(1.0)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", 2, 0).unwrap(),
            CellValue::Number(2.0)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", 3, 0).unwrap(),
            CellValue::Number(3.0)
        );
        assert_eq!(
            wb.sheet("Sheet1")
                .unwrap()
                .spill_origins()
                .get(&CellCoord::new(1, 0).unwrap()),
            Some(&(3, 1))
        );
    }

    #[test]
    fn sort_state_guard_cf_unmoved_anchor_and_outline_inheritance() {
        let mut wb = Workbook::new();
        let mut hist = CommandHistory::new();
        for r in 2..=5 {
            wb.set_cell_input("Sheet1", r, 0, &r.to_string()).unwrap();
        }
        wb.sheet_mut("Sheet1")
            .unwrap()
            .set_sort_state(Some(SortSpec {
                range: (CellCoord::new(2, 0).unwrap(), CellCoord::new(5, 1).unwrap()),
                keys: vec![SortKey {
                    col_offset: 0,
                    order: SortOrder::Ascending,
                    sort_on: SortOn::Values,
                    target_rgb: None,
                    case_sensitive: false,
                    custom_list: None,
                }],
                has_header: false,
                case_sensitive: false,
            }));
        // Excel lets rows and columns in: the sorted range and its key follow.
        let sorted = |wb: &Workbook| {
            let ss = wb.sheet("Sheet1").unwrap().sort_state().unwrap().clone();
            (ss.range.0, ss.range.1, ss.keys[0].col_offset)
        };
        let at = |r, c| CellCoord::new(r, c).unwrap();
        hist.execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 3, 1)),
            &mut wb,
        )
        .unwrap();
        assert_eq!(sorted(&wb), (at(2, 0), at(6, 1), 0));
        hist.execute(
            Box::new(ShiftColsRightCommand::new("Sheet1", 1, 1)),
            &mut wb,
        )
        .unwrap();
        assert_eq!(sorted(&wb), (at(2, 0), at(6, 2), 0));
        hist.undo(&mut wb).unwrap();
        hist.undo(&mut wb).unwrap();
        assert_eq!(sorted(&wb), (at(2, 0), at(5, 1), 0));
        wb.sheet_mut("Sheet1").unwrap().set_sort_state(None);

        // CF & DV whose sqref stays above start_row STILL shift formulas referencing rows >= start_row!
        let dxf = wb.intern_dxf(DxfStyle::default());
        hist.execute(
            Box::new(AddCfRuleCommand::new(
                "Sheet1",
                ConditionalFormatRule {
                    id: 0,
                    sqref: vec![(CellCoord::new(0, 0).unwrap(), CellCoord::new(1, 0).unwrap())],
                    priority: 1,
                    stop_if_true: false,
                    kind: CfRuleKind::Expression {
                        formula: "=A1>$C$10".to_string(),
                        dxf_id: Some(dxf),
                    },
                },
            )),
            &mut wb,
        )
        .unwrap();
        // Also test near-bottom sqref clamping on delta > 0
        hist.execute(
            Box::new(AddCfRuleCommand::new(
                "Sheet1",
                ConditionalFormatRule {
                    id: 0,
                    sqref: vec![(
                        CellCoord::new(crate::MAX_ROWS - 3, 2).unwrap(),
                        CellCoord::new(crate::MAX_ROWS - 2, 2).unwrap(),
                    )],
                    priority: 2,
                    stop_if_true: false,
                    kind: CfRuleKind::Blanks {
                        dxf_id: Some(dxf),
                        invert: false,
                    },
                },
            )),
            &mut wb,
        )
        .unwrap();
        let mut dv = ValidationRule::new(vec![(
            CellCoord::new(0, 1).unwrap(),
            CellCoord::new(1, 1).unwrap(),
        )]);
        dv.dv_type = ValidationType::List;
        dv.formula1 = Some("=$D$8:$D$12".to_string());
        hist.execute(Box::new(SetValidationCommand::new("Sheet1", dv)), &mut wb)
            .unwrap();

        hist.execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 5, 2)),
            &mut wb,
        )
        .unwrap();
        {
            let ws = wb.sheet("Sheet1").unwrap();
            assert!(matches!(
                &ws.cf_rules()[0].kind,
                CfRuleKind::Expression { formula, .. } if formula == "=A1>$C$12"
            ));
            assert_eq!(
                ws.cf_rules()[1].sqref,
                vec![(
                    CellCoord::new(crate::MAX_ROWS - 1, 2).unwrap(),
                    CellCoord::new(crate::MAX_ROWS - 1, 2).unwrap(),
                )]
            );
            assert_eq!(
                ws.validation_rules()[0].formula1.as_deref(),
                Some("=$D$10:$D$14")
            );
        }

        // Outline inheritance & collapsed state on row & col insert inside group
        let mut wb_ol = Workbook::new();
        let mut h_ol = CommandHistory::new();
        h_ol.execute(
            Box::new(GroupOutlineCommand::rows("Sheet1", 1, 3, true)),
            &mut wb_ol,
        )
        .unwrap();
        h_ol.execute(
            Box::new(ToggleOutlineGroupCommand::row("Sheet1", 4, true)),
            &mut wb_ol,
        )
        .unwrap();
        assert!(wb_ol.is_row_hidden("Sheet1", 2).unwrap());
        h_ol.execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 2, 1)),
            &mut wb_ol,
        )
        .unwrap();
        assert_eq!(wb_ol.sheet("Sheet1").unwrap().get_row_outline_level(2), 1);
        assert!(wb_ol.is_row_hidden("Sheet1", 1).unwrap());
        assert!(wb_ol.is_row_hidden("Sheet1", 2).unwrap());
        assert!(wb_ol.is_row_hidden("Sheet1", 3).unwrap());

        h_ol.execute(
            Box::new(GroupOutlineCommand::cols("Sheet1", 1, 3, true)),
            &mut wb_ol,
        )
        .unwrap();
        h_ol.execute(
            Box::new(ToggleOutlineGroupCommand::col("Sheet1", 4, true)),
            &mut wb_ol,
        )
        .unwrap();
        h_ol.execute(
            Box::new(ShiftColsRightCommand::new("Sheet1", 2, 1)),
            &mut wb_ol,
        )
        .unwrap();
        assert_eq!(wb_ol.sheet("Sheet1").unwrap().get_col_outline_level(2), 1);
        assert!(wb_ol.sheet("Sheet1").unwrap().is_col_hidden(1).unwrap());
        assert!(wb_ol.sheet("Sheet1").unwrap().is_col_hidden(2).unwrap());
        assert!(wb_ol.sheet("Sheet1").unwrap().is_col_hidden(3).unwrap());
    }

    #[test]
    fn autofilter_evaluates_formulas_before_recomputing_hidden_rows() {
        let mut wb = Workbook::new();
        let mut hist = CommandHistory::new();
        wb.set_cell_input("Sheet1", 0, 2, "10").unwrap(); // C1
        wb.set_cell_input("Sheet1", 2, 0, "Tag").unwrap(); // A3
        wb.set_cell_input("Sheet1", 3, 0, "=C1").unwrap(); // A4 = 10 -> shown
        wb.set_cell_input("Sheet1", 4, 0, "=C1+5").unwrap(); // A5 = 15
        hist.execute(
            Box::new(ToggleAutoFilterCommand::new(
                "Sheet1",
                Some((CellCoord::new(2, 0).unwrap(), CellCoord::new(4, 0).unwrap())),
                Some(true),
                None,
            )),
            &mut wb,
        )
        .unwrap();
        hist.execute(
            Box::new(ApplyColumnFilterCommand::new(
                "Sheet1",
                None,
                0,
                Some(FilterColumnRule::Values {
                    values: vec!["15".to_string()],
                    include_blank: false,
                    date_groups: Vec::new(),
                }),
            )),
            &mut wb,
        )
        .unwrap();
        assert!(wb.sheet("Sheet1").unwrap().is_row_filter_hidden(3).unwrap());
        assert!(!wb.sheet("Sheet1").unwrap().is_row_filter_hidden(4).unwrap());

        // Delete row C1? No, insert row above A3; A4 moves to A5 while referencing C1 (unchanged),
        // AND verify filter_hidden_rows remains consistent via eval-before-filter.
        hist.execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 2, 1)),
            &mut wb,
        )
        .unwrap();
        assert!(wb.sheet("Sheet1").unwrap().is_row_filter_hidden(4).unwrap());
        assert!(!wb.sheet("Sheet1").unwrap().is_row_filter_hidden(5).unwrap());
    }
}
