"""Excel Analysis ToolPak statistical & forecasting routines (lazy scipy.stats / numpy)."""

from __future__ import annotations

import math
from typing import Any


def read_numeric_columns(
    bridge: Any,
    ref: str,
    *,
    sheet: str | None = None,
    has_labels: bool = True,
) -> tuple[list[str], list[list[float]]]:
    """Read a rectangular range from ``bridge`` as named numeric columns."""
    sh = sheet or bridge.active_sheet()
    ts, _, ranges = bridge.resolve_reference_targets(ref.strip(), _default_sheet=sh)
    if not ranges:
        raise ValueError(f"Invalid Analysis ToolPak input range: {ref!r}")
    r0, c0, r1, c1 = ranges[0]
    if r0 > r1:
        r0, r1 = r1, r0
    if c0 > c1:
        c0, c1 = c1, c0
    labels: list[str] = []
    start_row = r0 + 1 if has_labels else r0
    for c in range(c0, c1 + 1):
        if has_labels:
            lbl = str(bridge.get_cell_value(ts, r0, c) or "").strip()
            labels.append(lbl or f"Column {c - c0 + 1}")
        else:
            labels.append(f"Column {c - c0 + 1}")

    cols: list[list[float]] = []
    for c in range(c0, c1 + 1):
        col_vals: list[float] = []
        for r in range(start_row, r1 + 1):
            v = bridge.get_cell_value(ts, r, c)
            if v is None or v == "":
                continue
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                col_vals.append(float(v))
            else:
                raise ValueError(f"Non-numeric cell in range at row {r + 1}, col {c + 1}: {v!r}")
        cols.append(col_vals)
    return labels, cols


def descriptive_statistics(
    values: list[float],
    *,
    confidence_level: float = 0.95,
) -> dict[str, Any]:
    """Compute Excel-compatible Descriptive Statistics summary."""
    import numpy as np
    from scipy import stats

    arr = np.asarray(values, dtype=float)
    n = int(arr.size)
    if n == 0:
        raise ValueError("Descriptive Statistics requires at least 1 numeric value")

    mean = float(np.mean(arr))
    median = float(np.median(arr))
    vmin = float(np.min(arr))
    vmax = float(np.max(arr))
    vrange = vmax - vmin
    vsum = float(np.sum(arr))

    # Mode matching Excel: most frequent value if count > 1 else None (#N/A)
    counts: dict[float, int] = {}
    for x in arr.tolist():
        counts[x] = counts.get(x, 0) + 1
    best_val, best_cnt = max(counts.items(), key=lambda kv: kv[1])
    mode_val: float | None = float(best_val) if best_cnt > 1 else None

    sd = float(np.std(arr, ddof=1)) if n > 1 else None
    var_s = float(np.var(arr, ddof=1)) if n > 1 else None
    se = (sd / math.sqrt(n)) if sd is not None else None
    skew = float(stats.skew(arr, bias=False)) if n >= 3 and sd and sd > 0 else None
    kurt = float(stats.kurtosis(arr, fisher=True, bias=False)) if n >= 4 and sd and sd > 0 else None
    ci = (
        float(stats.t.ppf(0.5 + confidence_level / 2.0, n - 1) * se)
        if se is not None and n > 1
        else None
    )

    return {
        "mean": mean,
        "standard_error": se,
        "median": median,
        "mode": mode_val,
        "standard_deviation": sd,
        "sample_variance": var_s,
        "kurtosis": kurt,
        "skewness": skew,
        "range": vrange,
        "minimum": vmin,
        "maximum": vmax,
        "sum": vsum,
        "count": n,
        "confidence_level": ci,
        "confidence_alpha": confidence_level,
    }


def correlation_matrix(columns: list[list[float]], labels: list[str] | None = None) -> dict[str, Any]:
    """Compute Pearson correlation matrix matching Excel Data Analysis Correlation."""
    import numpy as np

    if len({len(c) for c in columns}) != 1 or not columns or not columns[0]:
        raise ValueError("Correlation columns must be non-empty and have equal length")
    arr = np.asarray(columns, dtype=float)
    mat = np.corrcoef(arr)
    if arr.shape[0] == 1:
        mat = np.array([[1.0]])
    lbls = labels or [f"Column {i + 1}" for i in range(len(columns))]
    return {"labels": lbls, "matrix": mat.tolist()}


def covariance_matrix(columns: list[list[float]], labels: list[str] | None = None) -> dict[str, Any]:
    """Compute population covariance matrix matching Excel Data Analysis Covariance (ddof=0)."""
    import numpy as np

    if len({len(c) for c in columns}) != 1 or not columns or not columns[0]:
        raise ValueError("Covariance columns must be non-empty and have equal length")
    arr = np.asarray(columns, dtype=float)
    mat = np.cov(arr, ddof=0)
    if arr.shape[0] == 1:
        mat = np.array([[float(np.var(arr, ddof=0))]])
    lbls = labels or [f"Column {i + 1}" for i in range(len(columns))]
    return {"labels": lbls, "matrix": mat.tolist()}


def regression_ols(
    y: list[float],
    x_columns: list[list[float]],
    *,
    x_labels: list[str] | None = None,
    has_intercept: bool = True,
    alpha: float = 0.05,
) -> dict[str, Any]:
    """Multiple linear OLS regression producing full Excel Regression Statistics, ANOVA, and Coefficients."""
    import numpy as np
    from scipy import stats

    n = len(y)
    if n < 2:
        raise ValueError("Regression requires at least 2 observations")
    if not x_columns or any(len(col) != n for col in x_columns):
        raise ValueError("All X columns must match Y length")

    y_vec = np.asarray(y, dtype=float)
    x_mat = np.column_stack([np.asarray(c, dtype=float) for c in x_columns])
    k = x_mat.shape[1]
    labels = list(x_labels or [f"X Variable {i + 1}" for i in range(k)])

    if has_intercept:
        design = np.column_stack([np.ones(n, dtype=float), x_mat])
        coef_labels = ["Intercept"] + labels
        df_reg = k
        ss_tot = float(np.sum((y_vec - np.mean(y_vec)) ** 2))
    else:
        design = x_mat
        coef_labels = labels
        df_reg = k
        ss_tot = float(np.sum(y_vec**2))

    p = design.shape[1]
    df_res = n - p
    if df_res <= 0:
        raise ValueError("Regression degrees of freedom <= 0 (too few observations for predictors)")

    beta, *_ = np.linalg.lstsq(design, y_vec, rcond=None)
    fitted = design @ beta
    residuals = y_vec - fitted

    ss_res = float(np.sum(residuals**2))
    ss_reg = max(0.0, ss_tot - ss_res)
    ms_reg = ss_reg / df_reg
    ms_res = ss_res / df_res
    f_stat = ms_reg / ms_res if ms_res > 0 else float("inf")
    sig_f = float(stats.f.sf(f_stat, df_reg, df_res)) if math.isfinite(f_stat) else 0.0

    r_sq = ss_reg / ss_tot if ss_tot > 0 else 1.0
    mult_r = math.sqrt(max(0.0, min(1.0, r_sq)))
    denom_adj = n - 1 if has_intercept else n
    adj_r_sq = 1.0 - (1.0 - r_sq) * (denom_adj / df_res)
    std_err_reg = math.sqrt(ms_res)

    cov_beta = ms_res * np.linalg.pinv(design.T @ design)
    se_beta = np.sqrt(np.maximum(0.0, np.diag(cov_beta)))
    t_crit = float(stats.t.ppf(1.0 - alpha / 2.0, df_res))

    coef_rows: list[dict[str, Any]] = []
    for lbl, b_val, se_val in zip(coef_labels, beta.tolist(), se_beta.tolist()):
        t_stat = (b_val / se_val) if se_val > 0 else float("inf")
        p_val = float(2.0 * stats.t.sf(abs(t_stat), df_res)) if math.isfinite(t_stat) else 0.0
        lo = b_val - t_crit * se_val
        hi = b_val + t_crit * se_val
        coef_rows.append(
            {
                "name": lbl,
                "coefficient": float(b_val),
                "std_error": float(se_val),
                "t_stat": float(t_stat),
                "p_value": p_val,
                "lower": float(lo),
                "upper": float(hi),
            }
        )

    return {
        "multiple_r": mult_r,
        "r_square": r_sq,
        "adjusted_r_square": adj_r_sq,
        "standard_error": std_err_reg,
        "observations": n,
        "anova": {
            "df_regression": df_reg,
            "df_residual": df_res,
            "df_total": df_reg + df_res,
            "ss_regression": ss_reg,
            "ss_residual": ss_res,
            "ss_total": ss_tot,
            "ms_regression": ms_reg,
            "ms_residual": ms_res,
            "f_stat": float(f_stat),
            "significance_f": sig_f,
        },
        "coefficients": coef_rows,
        "predicted": [float(v) for v in fitted.tolist()],
        "residuals": [float(v) for v in residuals.tolist()],
    }


def histogram(values: list[float], bins: list[float] | None = None) -> dict[str, Any]:
    """Compute frequency counts matching Excel Histogram upper-inclusive bins + More."""
    import numpy as np

    if not values:
        raise ValueError("Histogram requires non-empty values")
    arr = np.asarray(values, dtype=float)
    if not bins:
        vmin, vmax = float(np.min(arr)), float(np.max(arr))
        k = max(1, int(round(math.sqrt(len(arr)))))
        step = (vmax - vmin) / k if vmax > vmin else 1.0
        sorted_bins = [vmin + step * (i + 1) for i in range(k)]
    else:
        sorted_bins = sorted(float(b) for b in bins)

    counts = [0] * (len(sorted_bins) + 1)
    for x in arr.tolist():
        placed = False
        for idx, b in enumerate(sorted_bins):
            if x <= b:
                counts[idx] += 1
                placed = True
                break
        if not placed:
            counts[-1] += 1

    total = len(arr)
    cum = 0
    rows: list[dict[str, Any]] = []
    for idx, cnt in enumerate(counts):
        cum += cnt
        label = str(sorted_bins[idx]) if idx < len(sorted_bins) else "More"
        rows.append(
            {
                "bin": sorted_bins[idx] if idx < len(sorted_bins) else None,
                "label": label,
                "frequency": cnt,
                "cumulative_pct": cum / total,
            }
        )
    return {"rows": rows, "total": total}


def anova_single_factor(
    groups: list[list[float]],
    *,
    labels: list[str] | None = None,
    alpha: float = 0.05,
) -> dict[str, Any]:
    """One-way ANOVA summary matching Excel Data Analysis Anova: Single Factor."""
    import numpy as np
    from scipy import stats

    clean = [np.asarray(g, dtype=float) for g in groups if len(g) > 0]
    k = len(clean)
    if k < 2:
        raise ValueError("Single-factor ANOVA requires at least 2 non-empty groups")
    n_tot = int(sum(g.size for g in clean))
    if n_tot <= k:
        raise ValueError("Total observations must exceed number of groups")

    lbls = labels or [f"Group {i + 1}" for i in range(k)]
    all_vals = np.concatenate(clean)
    grand_mean = float(np.mean(all_vals))

    summary_rows = []
    ss_between = 0.0
    ss_within = 0.0
    for lbl, g in zip(lbls, clean):
        cnt = int(g.size)
        s = float(np.sum(g))
        avg = float(np.mean(g))
        var = float(np.var(g, ddof=1)) if cnt > 1 else 0.0
        ss_between += cnt * (avg - grand_mean) ** 2
        ss_within += float(np.sum((g - avg) ** 2))
        summary_rows.append({"group": lbl, "count": cnt, "sum": s, "average": avg, "variance": var})

    df_b = k - 1
    df_w = n_tot - k
    ms_b = ss_between / df_b
    ms_w = ss_within / df_w
    f_val = ms_b / ms_w if ms_w > 0 else float("inf")
    p_val = float(stats.f.sf(f_val, df_b, df_w)) if math.isfinite(f_val) else 0.0
    f_crit = float(stats.f.ppf(1.0 - alpha, df_b, df_w))
    return {
        "summary": summary_rows,
        "ss_between": ss_between,
        "ss_within": ss_within,
        "ss_total": ss_between + ss_within,
        "df_between": df_b,
        "df_within": df_w,
        "df_total": df_b + df_w,
        "ms_between": ms_b,
        "ms_within": ms_w,
        "f_stat": float(f_val),
        "p_value": p_val,
        "f_crit": f_crit,
    }


def ttest_two_sample(
    a: list[float],
    b: list[float],
    *,
    mode: str = "unequal",  # "unequal" | "equal" | "paired"
    hypothesized_diff: float = 0.0,
    alpha: float = 0.05,
) -> dict[str, Any]:
    """Two-sample Student/Welch/Paired t-Test matching Excel Data Analysis t-Test output."""
    import numpy as np
    from scipy import stats

    x = np.asarray(a, dtype=float)
    y = np.asarray(b, dtype=float)
    n1, n2 = int(x.size), int(y.size)
    if n1 < 2 or n2 < 2:
        raise ValueError("t-Test requires at least 2 observations in each sample")

    m = mode.strip().lower()
    mean1, mean2 = float(np.mean(x)), float(np.mean(y))
    var1, var2 = float(np.var(x, ddof=1)), float(np.var(y, ddof=1))

    if m == "paired":
        if n1 != n2:
            raise ValueError("Paired t-Test requires equal sample sizes")
        d = x - y
        se = float(np.std(d, ddof=1) / math.sqrt(n1))
        df = float(n1 - 1)
        num = float(np.mean(d)) - hypothesized_diff
    elif m == "equal":
        df = float(n1 + n2 - 2)
        sp2 = (((n1 - 1) * var1) + ((n2 - 1) * var2)) / df
        se = math.sqrt(sp2 * (1.0 / n1 + 1.0 / n2))
        num = (mean1 - mean2) - hypothesized_diff
    elif m == "unequal":
        s1_n = var1 / n1
        s2_n = var2 / n2
        se = math.sqrt(s1_n + s2_n)
        den = (s1_n**2) / (n1 - 1) + (s2_n**2) / (n2 - 1)
        df = float(((s1_n + s2_n) ** 2) / den) if den > 0 else float(min(n1, n2) - 1)
        num = (mean1 - mean2) - hypothesized_diff
    else:
        raise ValueError(f"Unsupported t-test mode: {mode!r}")

    if se <= 1e-300:
        t_stat = 0.0 if abs(num) <= 1e-300 else math.copysign(float("inf"), num)
        p_two = 1.0 if abs(num) <= 1e-300 else 0.0
    else:
        t_stat = num / se
        p_two = float(2.0 * stats.t.sf(abs(t_stat), df))
    p_one = p_two / 2.0
    t_crit_one = float(stats.t.ppf(1.0 - alpha, df))
    t_crit_two = float(stats.t.ppf(1.0 - alpha / 2.0, df))
    return {
        "mode": m,
        "mean_1": mean1,
        "mean_2": mean2,
        "variance_1": var1,
        "variance_2": var2,
        "n_1": n1,
        "n_2": n2,
        "hypothesized_diff": hypothesized_diff,
        "df": df,
        "t_stat": float(t_stat),
        "p_one_tail": p_one,
        "t_crit_one_tail": t_crit_one,
        "p_two_tail": p_two,
        "t_crit_two_tail": t_crit_two,
    }


def moving_average(series: list[float], *, interval: int = 3) -> list[float | None]:
    """Excel ToolPak trailing moving average (`None` for the first ``interval - 1`` entries)."""
    k = max(1, int(interval))
    out: list[float | None] = []
    for i in range(len(series)):
        if i + 1 < k:
            out.append(None)
        else:
            out.append(sum(float(v) for v in series[i - k + 1 : i + 1]) / k)
    return out


def exponential_smoothing(series: list[float], *, damping_factor: float = 0.3) -> list[float | None]:
    """Excel ToolPak Exponential Smoothing (`damping = 1 - alpha`, first row = None)."""
    if not series:
        return []
    alpha = 1.0 - float(damping_factor)
    out: list[float | None] = [None]
    if len(series) == 1:
        return out
    prev_f = float(series[0])
    out.append(prev_f)
    for t in range(2, len(series)):
        f_t = alpha * float(series[t - 1]) + (1.0 - alpha) * prev_f
        out.append(f_t)
        prev_f = f_t
    return out


def write_toolpak_report(
    bridge: Any,
    sheet_name: str,
    rows: list[list[Any]],
    *,
    start_row: int = 0,
    start_col: int = 0,
    title: str = "Analysis ToolPak Output",
) -> str:
    """Write a rectangular ToolPak report table to ``sheet_name`` inside an undo group."""
    def _fmt(v: Any) -> str:
        if v is None:
            return ""
        if isinstance(v, bool):
            return "TRUE" if v else "FALSE"
        if isinstance(v, float):
            return repr(round(v, 10)) if math.isfinite(v) else "#NUM!"
        return str(v)

    edits = [
        (start_row + dr, start_col + dc, _fmt(v))
        for dr, r in enumerate(rows)
        for dc, v in enumerate(r)
    ]
    canonical_sheet = next(
        (s for s in bridge.sheet_names() if s.lower() == sheet_name.lower()),
        None,
    )
    target_sheet = canonical_sheet or sheet_name
    with bridge.undo_group(title):
        if canonical_sheet is None:
            bridge.add_sheet(target_sheet)
        bridge.set_range_inputs(edits, sheet=target_sheet)
    return target_sheet
