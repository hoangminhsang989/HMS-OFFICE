"""Excel Data -> Forecast Sheet generator using FORECAST.ETS & DrawingML charts."""

from __future__ import annotations

from datetime import date, datetime
import math
import statistics
from typing import TYPE_CHECKING, Any

import hms_excel_core

from hms_excel.bridge import quote_sheet_name

if TYPE_CHECKING:
    from hms_excel.bridge import WorkbookBridge

_MAX_FORECAST_STEPS = 1000


def _flatten_1d(
    bridge: WorkbookBridge,
    sheet: str,
    r0: int,
    c0: int,
    r1: int,
    c1: int,
) -> list[Any]:
    if r0 == r1:
        return [bridge.get_cell_value(r0, c, sheet=sheet) for c in range(c0, c1 + 1)]
    if c0 == c1:
        return [bridge.get_cell_value(r, c0, sheet=sheet) for r in range(r0, r1 + 1)]
    raise ValueError("Forecast timeline and values must each be a single row or single column")


def _coerce_float(val: Any) -> float | None:
    if isinstance(val, bool) or val is None:
        return None
    if isinstance(val, (int, float)):
        f = float(val)
        return f if math.isfinite(f) else None
    if isinstance(val, str):
        s = val.strip()
        if not s:
            return None
        try:
            f = float(s)
            return f if math.isfinite(f) else None
        except ValueError:
            return None
    return None


def _coerce_forecast_end(raw_end: float | int | str, date_1904: bool) -> float:
    if isinstance(raw_end, (int, float)) and not isinstance(raw_end, bool):
        f = float(raw_end)
        if not math.isfinite(f):
            raise ValueError(f"Forecast End must be finite, got {raw_end!r}")
        return f
    s = str(raw_end).strip()
    if not s:
        raise ValueError("Forecast End cannot be empty")
    parsed_num: float | None = None
    try:
        parsed_num = float(s)
    except ValueError:
        parsed_num = None
    if parsed_num is not None:
        if not math.isfinite(parsed_num):
            raise ValueError(f"Forecast End must be finite, got {raw_end!r}")
        return parsed_num
    dt: date | None = None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%m/%d/%Y"):
        try:
            dt = datetime.strptime(s, fmt).date()
            break
        except ValueError:
            continue
    if dt is not None:
        return float(
            hms_excel_core.datetime_parts_to_serial(
                dt.year, dt.month, dt.day, 0, 0, 0, bool(date_1904)
            )
        )
    raise ValueError(f"Invalid Forecast End value: {raw_end!r}")


def _next_forecast_sheet_name(existing: list[str], base: str = "Forecast") -> str:
    lower_set = {name.lower() for name in existing}
    if base.lower() not in lower_set:
        return base
    idx = 2
    while f"{base} {idx}".lower() in lower_set:
        idx += 1
    return f"{base} {idx}"


def create_forecast_sheet(
    bridge: WorkbookBridge,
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
    """Build a Forecast worksheet with ``FORECAST.ETS`` / ``CONFINT`` formulas and a Line chart."""
    src_sheet = source_sheet if source_sheet is not None else bridge.active_sheet()
    tl_sheet, _tl_a, tl_rngs = bridge.resolve_reference_targets(
        timeline_range, _default_sheet=src_sheet
    )
    vl_sheet, _vl_a, vl_rngs = bridge.resolve_reference_targets(
        values_range, _default_sheet=src_sheet
    )
    tl_r0, tl_c0, tl_r1, tl_c1 = tl_rngs[0]
    vl_r0, vl_c0, vl_r1, vl_c1 = vl_rngs[0]

    raw_ts = _flatten_1d(bridge, tl_sheet, tl_r0, tl_c0, tl_r1, tl_c1)
    raw_vs = _flatten_1d(bridge, vl_sheet, vl_r0, vl_c0, vl_r1, vl_c1)
    if len(raw_ts) != len(raw_vs) or len(raw_ts) < 2:
        raise ValueError("Timeline and Values ranges must have the same length (>= 2)")

    tl_header = "Timeline"
    vl_header = "Values"
    data_start = 0
    if _coerce_float(raw_ts[0]) is None and isinstance(raw_ts[0], str) and raw_ts[0].strip():
        tl_header = raw_ts[0].strip()
        if isinstance(raw_vs[0], str) and raw_vs[0].strip() and _coerce_float(raw_vs[0]) is None:
            vl_header = raw_vs[0].strip()
        data_start = 1

    pairs: list[tuple[float, float]] = []
    for t_raw, v_raw in zip(raw_ts[data_start:], raw_vs[data_start:]):
        tf = _coerce_float(t_raw)
        vf = _coerce_float(v_raw)
        if tf is not None and vf is not None:
            pairs.append((tf, vf))

    if len(pairs) < 2:
        raise ValueError("Forecast Sheet requires at least 2 numeric timeline/value points")

    pairs.sort(key=lambda p: p[0])
    deltas = [pairs[i + 1][0] - pairs[i][0] for i in range(len(pairs) - 1) if pairs[i + 1][0] > pairs[i][0]]
    if not deltas:
        raise ValueError("Timeline points must have increasing step intervals")
    step = float(statistics.median(deltas))
    last_t = pairs[-1][0]
    end_t = _coerce_forecast_end(forecast_end, bridge.get_date_1904())
    if end_t <= last_t + 1e-12:
        raise ValueError("Forecast End must be greater than the final timeline value")

    steps = int(round((end_t - last_t) / step))
    if steps < 1:
        steps = 1
    if last_t + step * steps > end_t + 1e-9 and steps > 1:
        steps -= 1
    steps = min(steps, _MAX_FORECAST_STEPS)

    tl_sample_r = tl_r0 + data_start if tl_r0 != tl_r1 else tl_r0
    tl_sample_c = tl_c0 if tl_r0 != tl_r1 else tl_c0 + data_start
    tl_style = bridge.get_cell_style(tl_sample_r, tl_sample_c, sheet=tl_sheet)
    tl_num_fmt = str(tl_style.get("num_fmt") or "")
    vl_num_fmt = str(
        bridge.get_cell_style(
            vl_r0 + data_start if vl_r0 != vl_r1 else vl_r0,
            vl_c0 if vl_r0 != vl_r1 else vl_c0 + data_start,
            sheet=vl_sheet,
        ).get("num_fmt")
        or ""
    )

    conf = float(confidence_level)
    if conf <= 0.0 or conf >= 1.0:
        raise ValueError("Confidence level must be strictly between 0 and 1")
    seas = int(seasonality)
    dcomp = int(data_completion)
    agg = int(aggregation)

    out_sheet = _next_forecast_sheet_name(bridge.sheet_names(), "Forecast")
    n_hist = len(pairs)
    last_hist_excel_row = n_hist + 1
    end_excel_row = last_hist_excel_row + steps

    edits: list[tuple[int, int, str]] = [
        (0, 0, tl_header),
        (0, 1, vl_header),
        (0, 2, f"Forecast({vl_header})"),
        (0, 3, f"Lower Confidence Bound({vl_header})"),
        (0, 4, f"Upper Confidence Bound({vl_header})"),
    ]
    for idx, (tv, yv) in enumerate(pairs):
        r = idx + 1
        edits.append((r, 0, repr(tv) if abs(tv - round(tv)) > 1e-12 else str(int(round(tv)))))
        edits.append((r, 1, repr(yv) if abs(yv - round(yv)) > 1e-12 else str(int(round(yv)))))

    anchor_ref = f"=B{last_hist_excel_row}"
    edits.append((last_hist_excel_row - 1, 2, anchor_ref))
    edits.append((last_hist_excel_row - 1, 3, anchor_ref))
    edits.append((last_hist_excel_row - 1, 4, anchor_ref))

    y_rng = f"$B$2:$B${last_hist_excel_row}"
    x_rng = f"$A$2:$A${last_hist_excel_row}"
    for k in range(1, steps + 1):
        r = last_hist_excel_row - 1 + k
        rr1 = r + 1
        next_t = last_t + step * k
        edits.append(
            (r, 0, repr(next_t) if abs(next_t - round(next_t)) > 1e-12 else str(int(round(next_t))))
        )
        edits.append(
            (r, 2, f"=FORECAST.ETS(A{rr1},{y_rng},{x_rng},{seas},{dcomp},{agg})")
        )
        edits.append(
            (
                r,
                3,
                f"=C{rr1}-FORECAST.ETS.CONFINT(A{rr1},{y_rng},{x_rng},{conf:g},{seas},{dcomp},{agg})",
            )
        )
        edits.append(
            (
                r,
                4,
                f"=C{rr1}+FORECAST.ETS.CONFINT(A{rr1},{y_rng},{x_rng},{conf:g},{seas},{dcomp},{agg})",
            )
        )

    chart_id: int | None = None
    with bridge.undo_group("Create Forecast Sheet"):
        bridge.add_sheet(out_sheet)
        bridge.set_range_inputs(edits, sheet=out_sheet)
        bridge.apply_style_range(
            0,
            0,
            0,
            4,
            {"font": {"bold": True}, "fill": {"pattern": "solid", "fg_rgb": 0xD9E1F2}},
            sheet=out_sheet,
        )
        if tl_num_fmt and hms_excel_core.is_date_number_format(tl_num_fmt):
            bridge.apply_style_range(
                1, 0, end_excel_row - 1, 0, {"num_fmt": tl_num_fmt}, sheet=out_sheet
            )
        if vl_num_fmt and vl_num_fmt.lower() != "general":
            bridge.apply_style_range(
                1, 1, end_excel_row - 1, 4, {"num_fmt": vl_num_fmt}, sheet=out_sheet
            )
        if include_chart:
            q_sheet = quote_sheet_name(out_sheet)
            cats = f"{q_sheet}!$A$2:$A${end_excel_row}"
            series = [
                {
                    "name": vl_header,
                    "name_formula": f"{q_sheet}!$B$1",
                    "categories_formula": cats,
                    "values_formula": f"{q_sheet}!$B$2:$B${last_hist_excel_row}",
                },
                {
                    "name": f"Forecast({vl_header})",
                    "name_formula": f"{q_sheet}!$C$1",
                    "categories_formula": cats,
                    "values_formula": f"{q_sheet}!$C$2:$C${end_excel_row}",
                },
                {
                    "name": f"Lower Confidence Bound({vl_header})",
                    "name_formula": f"{q_sheet}!$D$1",
                    "categories_formula": cats,
                    "values_formula": f"{q_sheet}!$D$2:$D${end_excel_row}",
                },
                {
                    "name": f"Upper Confidence Bound({vl_header})",
                    "name_formula": f"{q_sheet}!$E$1",
                    "categories_formula": cats,
                    "values_formula": f"{q_sheet}!$E$2:$E${end_excel_row}",
                },
            ]
            created = bridge.create_chart(
                "line",
                sheet=out_sheet,
                title=f"Forecast ({vl_header})",
                series=series,
                x=390.0,
                y=24.0,
                width=520.0,
                height=320.0,
                show_legend=True,
                legend_pos="bottom",
            )
            chart_id = int(created["id"])

    bridge.set_active_sheet(out_sheet)
    return {
        "sheet_name": out_sheet,
        "historical_count": n_hist,
        "forecast_count": steps,
        "end_row": end_excel_row - 1,
        "timeline_step": step,
        "chart_id": chart_id,
    }
