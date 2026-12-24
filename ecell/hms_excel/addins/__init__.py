"""Lightweight Office.js runtime & add-in manifest loader for HMS-ECELL."""

from hms_excel.addins.officejs_runtime import (
    OfficeManifestInfo,
    OfficeJsExecutionResult,
    OfficeJsRuntime,
    parse_office_manifest,
    transpile_async_await,
)

__all__ = [
    "OfficeJsExecutionResult",
    "OfficeJsRuntime",
    "OfficeManifestInfo",
    "parse_office_manifest",
    "transpile_async_await",
]
