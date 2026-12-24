"""Document Inspector coordination layer over WorkbookBridge and XML Signatures."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from hms_excel.security.xmldsig import verify_xlsx_bytes


def inspect_workbook_state(bridge: Any) -> dict[str, Any]:
    """Return full Document Inspector counts + signature verification status."""
    summary = dict(bridge.inspect_document())
    sig_statuses: list[dict[str, Any]] = []
    in_mem_count = int(summary.get("xml_signatures_count", 0))
    cur_path = getattr(bridge, "current_file_path", None)
    is_dirty = bool(getattr(bridge, "is_dirty", False))
    if in_mem_count > 0:
        if is_dirty:
            sig_statuses = [
                {
                    "part": p,
                    "valid": False,
                    "status": "invalidated_by_edits",
                    "error": "Workbook has unsaved modifications that invalidate existing signatures; save and re-sign.",
                }
                for p in bridge.list_ooxml_parts()
                if p.lower().startswith("_xmlsignatures/") and p.lower().endswith(".xml") and "/_rels/" not in p.lower()
            ]
        elif cur_path and Path(cur_path).is_file() and str(cur_path).lower().endswith((".xlsx", ".xlsm")):
            try:
                raw = Path(cur_path).read_bytes()
                sig_statuses = verify_xlsx_bytes(raw)
            except Exception as exc:
                sig_statuses = [
                    {
                        "part": "_xmlsignatures/sig1.xml",
                        "valid": False,
                        "status": "invalid_signature",
                        "error": str(exc),
                    }
                ]
        if not sig_statuses:
            sig_statuses = [
                {
                    "part": p,
                    "valid": False,
                    "status": "present_in_memory",
                    "error": "Save and re-verify workbook package to validate digests",
                }
                for p in bridge.list_ooxml_parts()
                if p.lower().startswith("_xmlsignatures/") and p.lower().endswith(".xml") and "/_rels/" not in p.lower()
            ]
    summary["signatures"] = sig_statuses
    return summary


def scrub_workbook_state(bridge: Any, categories: list[str]) -> dict[str, int]:
    """Undoably scrub selected metadata/annotation categories on ``bridge``."""
    return dict(bridge.scrub_document(categories))
