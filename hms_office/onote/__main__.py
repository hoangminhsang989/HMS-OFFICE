"""CLI entrypoint for HMS-ONOTE (OneNote replacement)."""

from __future__ import annotations

from hms_office.common.base_window import run_suite_app_cli
from hms_office.onote.app import ONoteMainWindow


def _headless_check() -> str:
    import json
    import hms_office_core

    nb = json.dumps({"title": "Check", "sections": [{"id": "s1", "title": "S", "pages": [{"id": "p1", "title": "P", "blocks": [{"id": "b1", "x": 10, "y": 10, "w": 200, "title": "Note", "body": "HMS-ENOTE OK"}]}]}]})
    hits = json.loads(hms_office_core.onote_search_json(nb, "HMS-ENOTE"))
    return f"HEADLESS_CHECK_OK (enote hits={len(hits)})"


def main(argv: list[str] | None = None) -> int:
    return run_suite_app_cli(
        "enote",
        lambda paths: ONoteMainWindow(runtime_paths=paths),
        _headless_check,
        argv=argv,
    )


if __name__ == "__main__":
    raise SystemExit(main())
