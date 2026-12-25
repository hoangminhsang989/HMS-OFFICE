"""The key a user signs PDF files with: kept in the settings folder, readable only by this Windows account."""

from __future__ import annotations

from datetime import datetime, timedelta, timezone
import hashlib
import json
from pathlib import Path
from typing import Any

from hms_office.common.i18n import tr
from hms_office.common.safe_files import write_text_file


def new_identity(common_name: str, *, org: str = "HMS-ESUITE", days_valid: int = 365) -> tuple[Any, Any]:
    """A new RSA key and a certificate that vouches for itself: ``(key, certificate)``."""
    from cryptography import x509
    from cryptography.hazmat.primitives import hashes
    from cryptography.hazmat.primitives.asymmetric import rsa
    from cryptography.x509.oid import NameOID

    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    # 64 characters is what the standard allows for a name
    subject = x509.Name(
        [
            x509.NameAttribute(NameOID.ORGANIZATION_NAME, org.strip()[:64] or "HMS-ESUITE"),
            x509.NameAttribute(NameOID.COMMON_NAME, common_name.strip()[:64] or "HMS Signer"),
        ]
    )
    now = datetime.now(timezone.utc)
    cert = (
        x509.CertificateBuilder()
        .subject_name(subject)
        .issuer_name(subject)
        .public_key(key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - timedelta(minutes=5))
        .not_valid_after(now + timedelta(days=max(1, int(days_valid))))
        .add_extension(x509.BasicConstraints(ca=False, path_length=None), critical=True)
        .sign(key, hashes.SHA256())
    )
    return key, cert


def load_identity(folder: Path, common_name: str) -> tuple[Any, Any]:
    """The key and certificate of this signer; made at the first signature and when the old one has expired."""
    from cryptography import x509
    from cryptography.hazmat.primitives import serialization

    from hms_office.outlok.store import dpapi_protect, dpapi_unprotect

    file = folder / f"{hashlib.sha256(common_name.strip().encode('utf-8')).hexdigest()[:16]}.json"
    try:
        saved = json.loads(file.read_text(encoding="utf-8"))
        cert = x509.load_pem_x509_certificate(saved["certificate"].encode("ascii"))
        if cert.not_valid_after_utc > datetime.now(timezone.utc):
            return serialization.load_pem_private_key(dpapi_unprotect(saved["key"]).encode("ascii"), None), cert
    except (OSError, ValueError, KeyError, TypeError):
        pass  # none yet, or it belongs to another Windows account

    key, cert = new_identity(common_name)
    pem = key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8, serialization.NoEncryption())
    locked = dpapi_protect(pem.decode("ascii"))
    if not locked.startswith("dpapi:"):
        raise RuntimeError(tr("Windows không bảo vệ được khóa ký.", "Windows could not protect the signing key.", "Windows에서 서명 키를 보호하지 못했습니다."))
    folder.mkdir(parents=True, exist_ok=True)
    saved = {"name": common_name.strip(), "certificate": cert.public_bytes(serialization.Encoding.PEM).decode("ascii"), "key": locked}
    write_text_file(file, json.dumps(saved, ensure_ascii=False, indent=1))
    return key, cert
