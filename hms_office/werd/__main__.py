"""CLI entrypoint for HMS-WERD (Word replacement)."""

from __future__ import annotations

from hms_office.common.base_window import run_suite_app_cli
from hms_office.werd.app import WerdMainWindow


def _headless_check() -> str:
    import json
    import hms_office_core

    sample = json.dumps({"blocks": [{"kind": "paragraph", "runs": [{"text": "HMS-EDOC OK", "bold": True}]}]})
    raw = hms_office_core.word_to_docx_bytes(sample, False)
    parsed = json.loads(hms_office_core.word_read_docx_bytes_json(bytes(raw)))
    txt = parsed["blocks"][0]["runs"][0]["text"]
    return f"HEADLESS_CHECK_OK (edoc docx={len(raw)}B text={txt!r})"


def main(argv: list[str] | None = None) -> int:
    return run_suite_app_cli(
        "edoc",
        lambda paths: WerdMainWindow(runtime_paths=paths),
        _headless_check,
        argv=argv,
    )


if __name__ == "__main__":
    raise SystemExit(main())
