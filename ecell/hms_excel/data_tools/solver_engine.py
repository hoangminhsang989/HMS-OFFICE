"""Excel Solver Optimization engine powered lazily by scipy.optimize (LP, GRG Nonlinear, Evolutionary)."""

from __future__ import annotations

from dataclasses import dataclass, field
import math
from typing import Any

from hms_excel.bridge import a1_to_coord, coord_to_a1


@dataclass
class SolverConstraint:
    """Single Solver constraint comparing cell value against constant/cell RHS or type rule."""

    cell: str
    op: str  # "<=", ">=", "=", "int", "bin", "dif"
    rhs: str | float | None = None

    def to_dict(self) -> dict[str, Any]:
        return {"cell": self.cell, "op": self.op, "rhs": self.rhs}

    @classmethod
    def from_dict(cls, raw: dict[str, Any]) -> "SolverConstraint":
        return cls(cell=str(raw["cell"]), op=str(raw["op"]), rhs=raw.get("rhs"))


@dataclass
class SolverModel:
    """Optimization problem specification over live workbook cells."""

    objective_cell: str
    sense: str = "max"  # "max" | "min" | "value"
    target_value: float = 0.0
    changing_cells: list[str] = field(default_factory=list)
    constraints: list[SolverConstraint] = field(default_factory=list)
    method: str = "grg_nonlinear"  # "simplex_lp" | "grg_nonlinear" | "evolutionary"
    assume_non_negative: bool = True
    max_iter: int = 200


@dataclass
class SolverResult:
    """Solver outcome including optimal variable values, constraints status, and report metadata."""

    success: bool
    status: int
    message: str
    method: str
    iterations: int
    original_values: list[float]
    final_values: list[float]
    original_objective: float
    final_objective: float
    constraint_rows: list[dict[str, Any]]
    committed: bool = False


def _split_sheet_cell(bridge: Any, ref: str, default_sheet: str) -> tuple[str, int, int]:
    sh, _, ranges = bridge.resolve_reference_targets(ref.strip(), _default_sheet=default_sheet)
    if not ranges:
        r, c = a1_to_coord(ref.strip())
        return (default_sheet, r, c)
    r0, c0, r1, c1 = ranges[0]
    if r0 != r1 or c0 != c1:
        raise ValueError(f"Expected single cell reference, got range {ref!r}")
    return (sh, r0, c0)


def _expand_changing_cells(bridge: Any, refs: list[str], default_sheet: str) -> list[tuple[str, int, int]]:
    out: list[tuple[str, int, int]] = []
    seen: set[tuple[str, int, int]] = set()
    for ref in refs:
        s = str(ref).strip()
        if not s:
            continue
        sh, _, ranges = bridge.resolve_reference_targets(s, _default_sheet=default_sheet)
        for r0, c0, r1, c1 in ranges:
            for r in range(min(r0, r1), max(r0, r1) + 1):
                for c in range(min(c0, c1), max(c0, c1) + 1):
                    key = (sh, r, c)
                    if key not in seen:
                        seen.add(key)
                        out.append(key)
    if not out:
        raise ValueError("Solver requires at least one changing variable cell")
    return out


def _as_float(val: Any) -> float:
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    if val is None or val == "":
        return 0.0
    raise ValueError(f"Non-numeric Solver cell value: {val!r}")


def _try_parse_rhs_float(rhs: Any) -> float | None:
    if isinstance(rhs, bool):
        return None
    if isinstance(rhs, (int, float)):
        return float(rhs)
    if rhs is None:
        return None
    s = str(rhs).strip()
    if not s:
        return None
    try:
        v = float(s)
    except ValueError:
        return None
    return v if math.isfinite(v) else None


def _resolve_rhs_value(bridge: Any, rhs: str | float | None, default_sheet: str) -> float:
    parsed = _try_parse_rhs_float(rhs)
    if parsed is not None:
        return parsed
    s = str(rhs or "0").strip()
    sh, r, c = _split_sheet_cell(bridge, s, default_sheet)
    return _as_float(bridge.get_cell_value(sh, r, c))


def solve_workbook_model(
    bridge: Any,
    model: SolverModel,
    *,
    sheet: str | None = None,
    apply_solution: bool = True,
    keep_best_on_abort: bool = False,
) -> SolverResult:
    """Solve ``model`` over ``bridge`` using lazy ``scipy.optimize`` backends."""
    import numpy as np
    from scipy.optimize import Bounds, differential_evolution, linprog, minimize

    default_sheet = sheet or bridge.active_sheet()
    obj_sh, obj_r, obj_c = _split_sheet_cell(bridge, model.objective_cell, default_sheet)
    var_coords = _expand_changing_cells(bridge, model.changing_cells, default_sheet)
    n_vars = len(var_coords)

    x0 = [_as_float(bridge.get_cell_value(sh, r, c)) for sh, r, c in var_coords]
    orig_obj = _as_float(bridge.get_cell_value(obj_sh, obj_r, obj_c))

    # Build variable bounds & constraints metadata
    lb = np.full(n_vars, 0.0 if model.assume_non_negative else -np.inf, dtype=float)
    ub = np.full(n_vars, np.inf, dtype=float)
    integrality = np.zeros(n_vars, dtype=int)
    is_binary = np.zeros(n_vars, dtype=bool)
    var_index_map = {coord: i for i, coord in enumerate(var_coords)}

    algebraic_constraints: list[tuple[tuple[str, int, int], str, str | float | None, SolverConstraint]] = []
    alldiff_groups: list[tuple[str, list[int]]] = []

    for con in model.constraints:
        op = con.op.strip().lower()
        if op in ("int", "bin"):
            # Can reference single cell or range of changing cells
            targets = _expand_changing_cells(bridge, [con.cell], default_sheet)
            for t in targets:
                if t not in var_index_map:
                    raise ValueError(f"{op} constraint must reference changing cells: {con.cell!r}")
                vi = var_index_map[t]
                integrality[vi] = 1
                if op == "bin":
                    is_binary[vi] = True
                    lb[vi] = max(lb[vi], 0.0)
                    ub[vi] = min(ub[vi], 1.0)
            continue
        if op == "dif":
            targets = _expand_changing_cells(bridge, [con.cell], default_sheet)
            grp = []
            for t in targets:
                if t not in var_index_map:
                    raise ValueError(f"AllDifferent constraint must reference changing cells: {con.cell!r}")
                vi = var_index_map[t]
                integrality[vi] = 1
                lb[vi] = max(lb[vi], 1.0)
                ub[vi] = min(ub[vi], float(len(targets)))
                grp.append(vi)
            alldiff_groups.append((con.cell, grp))
            continue
        if op not in ("<=", ">=", "="):
            raise ValueError(f"Unsupported Solver constraint op: {con.op!r}")
        c_sh, c_r, c_c = _split_sheet_cell(bridge, con.cell, default_sheet)
        direct_rhs = _try_parse_rhs_float(con.rhs)
        # Single variable direct bound optimization (e.g. B2 <= "50")
        if (c_sh, c_r, c_c) in var_index_map and direct_rhs is not None:
            vi = var_index_map[(c_sh, c_r, c_c)]
            if op == "<=":
                ub[vi] = min(ub[vi], direct_rhs)
            elif op == ">=":
                lb[vi] = max(lb[vi], direct_rhs)
            else:
                lb[vi] = max(lb[vi], direct_rhs)
                ub[vi] = min(ub[vi], direct_rhs)
            continue
        algebraic_constraints.append(((c_sh, c_r, c_c), op, con.rhs, con))

    def _eval_vec(x_vec: Any) -> tuple[float, list[tuple[float, float, str, SolverConstraint]]]:
        for (sh, r, c), val in zip(var_coords, x_vec):
            bridge._wb.set_cell_input(sh, r, c, repr(float(val)))
        bridge._wb.recalculate()
        obj_v = _as_float(bridge.get_cell_value(obj_sh, obj_r, obj_c))
        con_vals: list[tuple[float, float, str, SolverConstraint]] = []
        for (csh, cr, cc), op, rhs_spec, raw_con in algebraic_constraints:
            lhs_v = _as_float(bridge.get_cell_value(csh, cr, cc))
            rhs_v = _resolve_rhs_value(bridge, rhs_spec, default_sheet)
            con_vals.append((lhs_v, rhs_v, op, raw_con))
        return obj_v, con_vals

    sense = model.sense.strip().lower()
    method = model.method.strip().lower()
    if alldiff_groups and method in ("simplex_lp", "grg_nonlinear"):
        raise ValueError("AllDifferent (dif) constraints require the Evolutionary Solver method")

    prev_blocked = bridge.signalsBlocked()
    bridge.blockSignals(True)
    bridge._wb.begin_undo_group("__solver_probe")
    try:
        success = False
        status = -1
        message = ""
        nit = 0
        x_best = np.array(x0, dtype=float)

        if method == "simplex_lp":
            # Extract exact affine coefficients by evaluating basis vectors e_j relative to 0
            zeros = np.zeros(n_vars, dtype=float)
            f0, c0_list = _eval_vec(zeros)
            c_vec = np.zeros(n_vars, dtype=float)
            a_ub: list[list[float]] = []
            b_ub: list[float] = []
            a_eq: list[list[float]] = []
            b_eq: list[float] = []

            con_rows_zero = [lhs - rhs for lhs, rhs, _, _ in c0_list]
            a_con = np.zeros((len(c0_list), n_vars), dtype=float)
            for j in range(n_vars):
                ej = zeros.copy()
                ej[j] = 1.0
                fj, cj_list = _eval_vec(ej)
                c_vec[j] = fj - f0
                for ci_idx, (lhs, rhs, _, _) in enumerate(cj_list):
                    a_con[ci_idx, j] = (lhs - rhs) - con_rows_zero[ci_idx]

            for ci_idx, (_, _, op, _) in enumerate(c0_list):
                row_a = a_con[ci_idx]
                rhs0 = -con_rows_zero[ci_idx]
                if op == "<=":
                    a_ub.append(row_a.tolist())
                    b_ub.append(rhs0)
                elif op == ">=":
                    a_ub.append((-row_a).tolist())
                    b_ub.append(-rhs0)
                else:
                    a_eq.append(row_a.tolist())
                    b_eq.append(rhs0)

            obj_coeffs = -c_vec if sense == "max" else c_vec
            bounds_list = [(None if np.isneginf(lb[i]) else float(lb[i]), None if np.isposinf(ub[i]) else float(ub[i])) for i in range(n_vars)]
            if sense == "value":
                # Value-of target expressed as equality constraint c^T x + f0 == target_value
                a_eq.append(c_vec.tolist())
                b_eq.append(float(model.target_value) - f0)
                obj_coeffs = np.zeros(n_vars, dtype=float)

            res = linprog(
                c=obj_coeffs,
                A_ub=np.array(a_ub) if a_ub else None,
                b_ub=np.array(b_ub) if b_ub else None,
                A_eq=np.array(a_eq) if a_eq else None,
                b_eq=np.array(b_eq) if b_eq else None,
                bounds=bounds_list,
                integrality=integrality if np.any(integrality) else None,
                method="highs",
            )
            success = bool(res.success)
            status = int(res.status)
            message = str(res.message)
            nit = int(getattr(res, "nit", 0))
            if res.x is not None:
                x_best = np.array(res.x, dtype=float)

        elif method == "grg_nonlinear":
            def _obj_fn(xv: Any) -> float:
                ov, _ = _eval_vec(xv)
                if sense == "max":
                    return -ov
                if sense == "value":
                    return (ov - float(model.target_value)) ** 2
                return ov

            slsqp_cons: list[dict[str, Any]] = []
            for idx, (_, op, _, _) in enumerate(algebraic_constraints):
                def _make_con(ci: int, cop: str) -> Any:
                    def _cf(xv: Any) -> float:
                        _, cl = _eval_vec(xv)
                        lv, rv, _, _ = cl[ci]
                        return (rv - lv) if cop == "<=" else (lv - rv)
                    return _cf

                ctype = "eq" if op == "=" else "ineq"
                slsqp_cons.append({"type": ctype, "fun": _make_con(idx, op)})

            bnds = Bounds(lb, ub)
            res = minimize(
                _obj_fn,
                x_best,
                method="SLSQP",
                bounds=bnds,
                constraints=slsqp_cons,
                options={"maxiter": int(model.max_iter), "ftol": 1e-8},
            )
            x_cand = np.array(res.x, dtype=float)
            if np.any(integrality):
                for i in range(n_vars):
                    if integrality[i]:
                        x_cand[i] = float(round(x_cand[i]))
            x_best = np.clip(x_cand, lb, ub)
            success = bool(res.success)
            status = int(res.status)
            message = str(res.message)
            nit = int(getattr(res, "nit", 0))

        elif method == "evolutionary":
            # Replace infinite bounds with safe finite envelope for Differential Evolution
            de_lb = np.where(np.isfinite(lb), lb, np.minimum(0.0, np.array(x0) - 100.0))
            de_ub = np.where(np.isfinite(ub), ub, np.maximum(100.0, np.array(x0) + 100.0))

            def _de_fn(xv: Any) -> float:
                xv_use = np.array(xv, dtype=float)
                for i in range(n_vars):
                    if integrality[i]:
                        xv_use[i] = float(round(xv_use[i]))
                ov, cl = _eval_vec(xv_use)
                base = -ov if sense == "max" else ((ov - float(model.target_value)) ** 2 if sense == "value" else ov)
                penalty = 0.0
                for lv, rv, cop, _ in cl:
                    if cop == "<=" and lv > rv:
                        penalty += (lv - rv) ** 2 + 10.0 * (lv - rv)
                    elif cop == ">=" and lv < rv:
                        penalty += (rv - lv) ** 2 + 10.0 * (rv - lv)
                    elif cop == "=":
                        penalty += (lv - rv) ** 2
                for _lbl, grp in alldiff_groups:
                    vals = [int(round(xv_use[i])) for i in grp]
                    dups = len(vals) - len(set(vals))
                    if dups > 0:
                        penalty += 1e5 * dups
                return base + 1e4 * penalty

            res = differential_evolution(
                _de_fn,
                list(zip(de_lb, de_ub)),
                maxiter=max(20, int(model.max_iter)),
                seed=42,
                tol=1e-6,
            )
            x_cand = np.array(res.x, dtype=float)
            for i in range(n_vars):
                if integrality[i]:
                    x_cand[i] = float(round(x_cand[i]))
            x_best = np.clip(x_cand, de_lb, de_ub)
            success = bool(res.success)
            status = 0 if success else 1
            message = str(res.message)
            nit = int(getattr(res, "nit", 0))
        else:
            raise ValueError(f"Unsupported Solver method: {model.method!r}")

        final_obj, _ = _eval_vec(x_best)
        all_feasible = all(
            (lb[i] - 1e-6 <= x_best[i] <= ub[i] + 1e-6)
            and (not integrality[i] or abs(x_best[i] - round(x_best[i])) <= 1e-6)
            for i in range(n_vars)
        )
        constraint_rows: list[dict[str, Any]] = []
        for (csh, cr, cc), op, rhs_spec, _ in algebraic_constraints:
            lv = _as_float(bridge.get_cell_value(csh, cr, cc))
            rv = _resolve_rhs_value(bridge, rhs_spec, default_sheet)
            if op == "<=":
                diff = rv - lv
                feasible = diff >= -1e-6
                status_str = "Violated" if not feasible else ("Binding" if abs(diff) <= 1e-6 else "Not Binding")
                slack = diff
            elif op == ">=":
                diff = lv - rv
                feasible = diff >= -1e-6
                status_str = "Violated" if not feasible else ("Binding" if abs(diff) <= 1e-6 else "Not Binding")
                slack = diff
            else:
                err = abs(lv - rv)
                feasible = err <= 1e-6
                status_str = "Binding" if feasible else "Violated"
                slack = err
            if not feasible:
                all_feasible = False
            constraint_rows.append(
                {
                    "cell": f"{csh}!{coord_to_a1(cr, cc)}",
                    "cell_value": lv,
                    "formula": f"{op} {rv:g}",
                    "status": status_str,
                    "slack": slack,
                }
            )
        for vi, (sh, r, c) in enumerate(var_coords):
            if integrality[vi]:
                ok_int = abs(x_best[vi] - round(x_best[vi])) <= 1e-6
                if is_binary[vi] and round(x_best[vi]) not in (0, 1):
                    ok_int = False
                if not ok_int:
                    all_feasible = False
                constraint_rows.append(
                    {
                        "cell": f"{sh}!{coord_to_a1(r, c)}",
                        "cell_value": float(x_best[vi]),
                        "formula": "Binary" if is_binary[vi] else "Integer",
                        "status": "Satisfied" if ok_int else "Violated",
                        "slack": 0.0,
                    }
                )
        for cell_ref, grp in alldiff_groups:
            vals = [int(round(x_best[i])) for i in grp]
            dups = len(vals) - len(set(vals))
            if dups > 0:
                all_feasible = False
            constraint_rows.append(
                {
                    "cell": cell_ref,
                    "cell_value": float(len(set(vals))),
                    "formula": "AllDifferent",
                    "status": "Satisfied" if dups == 0 else "Violated",
                    "slack": float(dups),
                }
            )
        if not all_feasible:
            success = False
            status = 1
            if "constraint" not in message.lower():
                message = f"{message} (solution violates bounds or constraints)" if message else "Solution violates bounds or constraints"

    finally:
        bridge._wb.cancel_undo_group()
        bridge._wb.recalculate()
        bridge.blockSignals(prev_blocked)

    committed = False
    if apply_solution and (success or keep_best_on_abort):
        with bridge.undo_group("Solver Solution"):
            edits_by_sheet: dict[str, list[tuple[int, int, str]]] = {}
            for (sh, r, c), val in zip(var_coords, x_best):
                edits_by_sheet.setdefault(sh, []).append((r, c, repr(float(val))))
            for sh, edits in edits_by_sheet.items():
                bridge.set_range_inputs(edits, sheet=sh)
        committed = True

    return SolverResult(
        success=success,
        status=status,
        message=message,
        method=method,
        iterations=nit,
        original_values=x0,
        final_values=[float(v) for v in x_best],
        original_objective=orig_obj,
        final_objective=final_obj,
        constraint_rows=constraint_rows,
        committed=committed,
    )


def generate_answer_report(bridge: Any, model: SolverModel, result: SolverResult) -> str:
    """Create a worksheet containing a Solver Answer Report and return its sheet name."""
    existing = {s.lower() for s in bridge.sheet_names()}
    idx = 1
    while f"answer report {idx}" in existing:
        idx += 1
    sheet_name = f"Answer Report {idx}"

    rows: list[list[str]] = [
        ["HMS-ECELL Solver Answer Report", "", "", "", ""],
        ["Method", result.method, "Status", "Converged" if result.success else "Stopped", ""],
        ["", "", "", "", ""],
        ["Objective Cell", "Cell", "Original Value", "Final Value", ""],
        ["Objective", model.objective_cell, f"{result.original_objective:g}", f"{result.final_objective:g}", ""],
        ["", "", "", "", ""],
        ["Variable Cells", "Cell", "Original Value", "Final Value", ""],
    ]
    var_coords = _expand_changing_cells(bridge, model.changing_cells, bridge.active_sheet())
    for (sh, r, c), ov, fv in zip(var_coords, result.original_values, result.final_values):
        rows.append(["Var", f"{sh}!{coord_to_a1(r, c)}", f"{ov:g}", f"{fv:g}", ""])
    rows.append(["", "", "", "", ""])
    rows.append(["Constraints", "Cell", "Cell Value", "Formula", "Status / Slack"])
    for cr in result.constraint_rows:
        rows.append(
            [
                "Constraint",
                str(cr["cell"]),
                f"{float(cr['cell_value']):g}",
                str(cr["formula"]),
                f"{cr['status']} (slack={float(cr['slack']):.6g})",
            ]
        )

    edits = [
        (dr, dc, val)
        for dr, row in enumerate(rows)
        for dc, val in enumerate(row)
        if val != ""
    ]
    with bridge.undo_group("Solver Answer Report"):
        bridge.add_sheet(sheet_name)
        bridge.set_range_inputs(edits, sheet=sheet_name)
    return sheet_name
