"""CLI entrypoint for HMS-EPDF (Adobe Acrobat / Foxit PDF replacement)."""

from __future__ import annotations

from hms_office.common.base_window import run_suite_app_cli
from hms_office.epdf.app import EPdfMainWindow


def _headless_check() -> str:
    from hms_office.epdf.pdf_engine import PdfDocumentEngine

    eng = PdfDocumentEngine()
    try:
        eng.new_blank("HMS-EPDF Self Check")
        hits = eng.search_text("HMS-EPDF")
        return f"HEADLESS_CHECK_OK (epdf pages={eng.page_count} hits={len(hits)})"
    finally:
        eng.close()


def main(argv: list[str] | None = None) -> int:
    return run_suite_app_cli(
        "epdf",
        lambda paths: EPdfMainWindow(runtime_paths=paths),
        _headless_check,
        argv=argv,
    )


if __name__ == "__main__":
    raise SystemExit(main())
