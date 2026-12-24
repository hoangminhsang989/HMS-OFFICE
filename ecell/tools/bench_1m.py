"""1,000,000-formula-cell build + parallel Rayon recalculation benchmark for HMS-ECELL."""

from __future__ import annotations

import argparse
import gc
import time

import psutil
from hms_excel_core import PyWorkbook


def _rss_mb() -> float:
    return psutil.Process().memory_info().rss / (1024.0 * 1024.0)


def run_benchmark(cell_count: int) -> dict[str, float | int | bool]:
    rows = cell_count // 2
    t_gen0 = time.perf_counter()
    entries: list[tuple[int, int, str]] = [
        (r, 0, f"={r + 1}*2") for r in range(rows)
    ] + [
        (r, 1, f"=A{r + 1}+10") for r in range(rows)
    ]
    gen_ms = (time.perf_counter() - t_gen0) * 1000.0

    # Sequential baseline
    wb_seq = PyWorkbook()
    wb_seq.set_calc_mode("manual")
    wb_seq.set_parallel_recalc(False)

    t0 = time.perf_counter()
    inserted_seq = wb_seq.set_cells_bulk("Sheet1", entries)
    seq_bulk_ms = (time.perf_counter() - t0) * 1000.0

    t1 = time.perf_counter()
    wb_seq.recalculate()
    seq_recalc_wall_ms = (time.perf_counter() - t1) * 1000.0
    seq_stats = wb_seq.recalc_stats()

    last_seq_row = rows - 1
    seq_a = wb_seq.get_cell_value("Sheet1", last_seq_row, 0)
    seq_b = wb_seq.get_cell_value("Sheet1", last_seq_row, 1)
    sample_indices = (0, 1, rows // 2, last_seq_row - 1, last_seq_row)
    seq_samples = [
        (
            r,
            wb_seq.get_cell_value("Sheet1", r, 0),
            wb_seq.get_cell_value("Sheet1", r, 1),
        )
        for r in sample_indices
    ]
    rss_after_seq_mb = _rss_mb()
    del wb_seq
    gc.collect()

    # Parallel Rayon pass
    wb_par = PyWorkbook()
    wb_par.set_calc_mode("manual")
    wb_par.set_parallel_recalc(True)

    t2 = time.perf_counter()
    inserted_par = wb_par.set_cells_bulk("Sheet1", entries)
    par_bulk_ms = (time.perf_counter() - t2) * 1000.0

    t3 = time.perf_counter()
    wb_par.recalculate()
    par_recalc_wall_ms = (time.perf_counter() - t3) * 1000.0
    par_stats = wb_par.recalc_stats()
    rss_after_par_mb = _rss_mb()

    parity_ok = inserted_seq == len(entries) and inserted_par == len(entries)
    for r, exp_a, exp_b in seq_samples:
        if (
            wb_par.get_cell_value("Sheet1", r, 0) != exp_a
            or wb_par.get_cell_value("Sheet1", r, 1) != exp_b
        ):
            parity_ok = False
            break

    expected_a = float(rows * 2)
    expected_b = float(rows * 2 + 10)
    if seq_a != expected_a or seq_b != expected_b:
        parity_ok = False

    seq_rust_ms = float(seq_stats["last_recalc_ms"])
    par_rust_ms = float(par_stats["last_recalc_ms"])
    speedup = (seq_rust_ms / par_rust_ms) if par_rust_ms > 0.0 else 0.0

    return {
        "cell_count": len(entries),
        "gen_ms": gen_ms,
        "seq_bulk_ms": seq_bulk_ms,
        "seq_recalc_ms": seq_rust_ms,
        "seq_recalc_wall_ms": seq_recalc_wall_ms,
        "par_bulk_ms": par_bulk_ms,
        "par_recalc_ms": par_rust_ms,
        "par_recalc_wall_ms": par_recalc_wall_ms,
        "par_threads": int(par_stats["last_recalc_threads"]),
        "eval_cell_count": int(par_stats["last_eval_cell_count"]),
        "speedup": speedup,
        "rss_after_seq_mb": rss_after_seq_mb,
        "rss_after_par_mb": rss_after_par_mb,
        "parity_ok": parity_ok,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Benchmark 1,000,000-cell bulk insert and recalculation")
    parser.add_argument("--cells", type=int, default=1_000_000, help="Even number of formula cells to evaluate")
    args = parser.parse_args()
    if args.cells < 2 or args.cells % 2 != 0:
        raise SystemExit("--cells must be an even integer >= 2")

    metrics = run_benchmark(args.cells)
    print(f"BENCH_1M cells={metrics['cell_count']} gen_ms={metrics['gen_ms']:.2f}")
    print(
        "SEQUENTIAL "
        f"bulk_ms={metrics['seq_bulk_ms']:.2f} "
        f"recalc_ms={metrics['seq_recalc_ms']:.2f} "
        f"wall_ms={metrics['seq_recalc_wall_ms']:.2f} "
        f"rss_mb={metrics['rss_after_seq_mb']:.2f}"
    )
    print(
        "PARALLEL   "
        f"bulk_ms={metrics['par_bulk_ms']:.2f} "
        f"recalc_ms={metrics['par_recalc_ms']:.2f} "
        f"wall_ms={metrics['par_recalc_wall_ms']:.2f} "
        f"threads={metrics['par_threads']} "
        f"eval_cells={metrics['eval_cell_count']} "
        f"speedup={metrics['speedup']:.2f}x "
        f"rss_mb={metrics['rss_after_par_mb']:.2f} "
        f"parity_ok={metrics['parity_ok']}"
    )
    if not metrics["parity_ok"]:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
