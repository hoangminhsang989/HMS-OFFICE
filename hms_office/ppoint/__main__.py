"""CLI entrypoint for HMS-PPOINT (PowerPoint replacement)."""

from __future__ import annotations

from hms_office.common.base_window import run_suite_app_cli
from hms_office.ppoint.app import PPointMainWindow


def _headless_check() -> str:
    import json
    import hms_office_core

    sample = json.dumps({
        "slide_width_pt": 960.0,
        "slide_height_pt": 540.0,
        "slides": [{"bg_color": "#FFFFFF", "elements": [{"id": "s1", "kind": "textbox", "x_pt": 40, "y_pt": 40, "w_pt": 400, "h_pt": 80, "text": "HMS-ESHOW OK"}]}],
    })
    raw = hms_office_core.ppt_to_pptx_bytes(sample, False)
    back = json.loads(hms_office_core.ppt_read_pptx_bytes_json(bytes(raw)))
    return f"HEADLESS_CHECK_OK (eshow pptx={len(raw)}B slides={len(back['slides'])})"


def main(argv: list[str] | None = None) -> int:
    return run_suite_app_cli(
        "eshow",
        lambda paths: PPointMainWindow(runtime_paths=paths),
        _headless_check,
        argv=argv,
    )


if __name__ == "__main__":
    raise SystemExit(main())
