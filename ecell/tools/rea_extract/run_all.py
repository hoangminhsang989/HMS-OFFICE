"""CLI orchestrator running TypeLib, NUB UIFILE, and icon extraction from Office16."""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Any

from tools.rea_extract.icon_dump import extract_icons
from tools.rea_extract.nub_ui_dump import extract_ui_specs
from tools.rea_extract.typelib_dump import extract_typelib

DEFAULT_OFFICE16_DIR = Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16")


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[2]


def run_extraction(
    office_dir: Path | str | None = None,
    spec_dir: Path | str | None = None,
    icons_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Run all Office16 read-only extractors and return extraction counts."""
    root = _repo_root()
    src_dir = Path(office_dir) if office_dir is not None else DEFAULT_OFFICE16_DIR
    out_spec_dir = Path(spec_dir) if spec_dir is not None else root / "data" / "excel_spec"
    out_icons_dir = Path(icons_dir) if icons_dir is not None else root / "resources" / "icons"

    if not src_dir.is_dir():
        raise FileNotFoundError(f"Office16 directory not found: {src_dir}")

    typelib_result = extract_typelib(src_dir / "EXCEL.EXE", out_spec_dir / "typelib.json")
    ui_result = extract_ui_specs(src_dir, out_spec_dir)
    icon_count = extract_icons(src_dir, out_icons_dir)

    return {
        "office_dir": str(src_dir),
        "spec_dir": str(out_spec_dir),
        "icons_dir": str(out_icons_dir),
        "type_info_count": typelib_result["type_info_count"],
        "enum_count": typelib_result["enum_count"],
        "excel_uifile_count": ui_result["sources"]["EXCEL.EXE"]["uifile_count"],
        "common_uifile_count": ui_result["sources"]["XLINTL32.COMMON.DLL"]["uifile_count"],
        "icon_count": icon_count,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Extract Excel UI/TypeLib/icon specs from Office16")
    parser.add_argument("--office-dir", type=Path, default=DEFAULT_OFFICE16_DIR)
    parser.add_argument("--spec-dir", type=Path, default=None)
    parser.add_argument("--icons-dir", type=Path, default=None)
    args = parser.parse_args(argv)

    summary = run_extraction(
        office_dir=args.office_dir,
        spec_dir=args.spec_dir,
        icons_dir=args.icons_dir,
    )
    print(
        f"Extracted {summary['type_info_count']} TypeInfos, "
        f"{summary['excel_uifile_count']}+{summary['common_uifile_count']} UIFILEs, "
        f"and {summary['icon_count']} icons into {summary['spec_dir']} & {summary['icons_dir']}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
