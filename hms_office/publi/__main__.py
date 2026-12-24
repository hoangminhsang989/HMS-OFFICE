"""CLI entrypoint for HMS-PUBLI (Publisher replacement)."""

from __future__ import annotations

from hms_office.common.base_window import run_suite_app_cli
from hms_office.publi.app import PubliMainWindow


def _headless_check() -> str:
    import json
    import hms_office_core

    sample = json.dumps({"title": "Card", "width_mm": 90.0, "height_mm": 54.0, "pages": [{"id": "p1", "name": "Front", "frames": [{"id": "f1", "kind": "rect", "x_mm": 5, "y_mm": 5, "w_mm": 80, "h_mm": 44, "fill_color": "#077568"}]}]})
    svg = hms_office_core.publi_page_svg(sample, 0)
    return f"HEADLESS_CHECK_OK (eprint svg_len={len(svg)})"


def main(argv: list[str] | None = None) -> int:
    return run_suite_app_cli(
        "eprint",
        lambda paths: PubliMainWindow(runtime_paths=paths),
        _headless_check,
        argv=argv,
    )


if __name__ == "__main__":
    raise SystemExit(main())
