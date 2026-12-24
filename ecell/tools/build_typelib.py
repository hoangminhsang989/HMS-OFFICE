"""CLI utility to build ``hms_excel/bin/hms_excel.tlb`` offline on Windows."""

from __future__ import annotations

from pathlib import Path
import sys

REPO_ROOT = Path(__file__).resolve().parents[1]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from hms_excel.automation.typelib_builder import build_typelib_file  # noqa: E402


def main() -> int:
    target = REPO_ROOT / "hms_excel" / "bin" / "hms_excel.tlb"
    built = build_typelib_file(target)
    print(f"Built {built} ({built.stat().st_size} bytes)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
