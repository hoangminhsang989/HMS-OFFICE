"""Security utilities: OOXML XML Digital Signatures (_xmlsignatures/), Windows Cert Store, and Document Inspector."""

from __future__ import annotations

from hms_excel.security.inspector import inspect_workbook_state, scrub_workbook_state
from hms_excel.security.win_certstore import (
    WinCertificateInfo,
    list_store_certificates,
    sign_digest_with_store_cert,
    verify_cert_chain_windows,
)
from hms_excel.security.xmldsig import (
    generate_self_signed_certificate,
    load_pkcs12_credentials,
    sign_xlsx_bytes,
    verify_xlsx_bytes,
)

__all__ = [
    "WinCertificateInfo",
    "generate_self_signed_certificate",
    "inspect_workbook_state",
    "list_store_certificates",
    "load_pkcs12_credentials",
    "scrub_workbook_state",
    "sign_digest_with_store_cert",
    "sign_xlsx_bytes",
    "verify_cert_chain_windows",
    "verify_xlsx_bytes",
]
