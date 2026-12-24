"""CLI entrypoint for HMS-OFICE Suite Hub."""

from __future__ import annotations

import sys

from hms_office.common.base_window import run_suite_app_cli
from hms_office.hub.app import HubMainWindow


def _headless_check() -> str:
    import hms_office_core

    return f"HEADLESS_CHECK_OK ({hms_office_core.suite_brand()} {hms_office_core.version()} hub)"


def main(argv: list[str] | None = None) -> int:
    return run_suite_app_cli(
        "esuite",
        lambda paths: HubMainWindow(runtime_paths=paths),
        _headless_check,
        argv=argv,
    )


if __name__ == "__main__":
    raise SystemExit(main())
