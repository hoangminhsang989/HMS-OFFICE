"""CLI entrypoint for HMS-OUTLOK (Outlook replacement)."""

from __future__ import annotations

from hms_office.common.base_window import run_suite_app_cli
from hms_office.outlok.app import OutlokMainWindow


def _headless_check() -> str:
    import json
    import hms_office_core

    ics = hms_office_core.outlok_build_ics(json.dumps([{"uid": "1", "summary": "Test", "dtstart": "20261203T090000", "dtend": "", "location": "", "description": ""}]))
    evs = json.loads(hms_office_core.outlok_parse_ics_json(ics))
    return f"HEADLESS_CHECK_OK (email events={len(evs)})"


def main(argv: list[str] | None = None) -> int:
    return run_suite_app_cli(
        "email",
        lambda paths: OutlokMainWindow(runtime_paths=paths),
        _headless_check,
        argv=argv,
    )


if __name__ == "__main__":
    raise SystemExit(main())
