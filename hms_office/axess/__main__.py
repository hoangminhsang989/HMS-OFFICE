"""CLI entrypoint for HMS-AXESS (Access replacement)."""

from __future__ import annotations

from hms_office.axess.app import AxessMainWindow
from hms_office.axess.db_engine import AxessDatabase
from hms_office.common.base_window import run_suite_app_cli


def _headless_check() -> str:
    db = AxessDatabase(":memory:")
    try:
        cols, rows = db.execute_sql("SELECT COUNT(*) FROM DonHang")
        return f"HEADLESS_CHECK_OK (edata tables={len(db.list_tables())} orders={rows[0][0]})"
    finally:
        db.close()


def main(argv: list[str] | None = None) -> int:
    return run_suite_app_cli(
        "edata",
        lambda paths: AxessMainWindow(runtime_paths=paths),
        _headless_check,
        argv=argv,
    )


if __name__ == "__main__":
    raise SystemExit(main())
