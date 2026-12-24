"""Windows CryptoAPI / CNG certificate store enumeration, signing, and trust-chain validation."""

from __future__ import annotations

import ctypes
from ctypes import wintypes
from dataclasses import dataclass
import hashlib
import sys
from typing import Any, Sequence

from cryptography import x509
from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric import dsa, ec, rsa

_IS_WINDOWS = sys.platform == "win32"

_X509_ASN_ENCODING = 0x00000001
_PKCS_7_ASN_ENCODING = 0x00010000
_CERT_ENCODING = _X509_ASN_ENCODING | _PKCS_7_ASN_ENCODING

_CERT_STORE_PROV_MEMORY = ctypes.c_void_p(2)
_CERT_STORE_PROV_SYSTEM_W = ctypes.c_void_p(10)

_CERT_SYSTEM_STORE_CURRENT_USER = 0x00010000
_CERT_SYSTEM_STORE_LOCAL_MACHINE = 0x00020000
_CERT_STORE_OPEN_EXISTING_FLAG = 0x00004000
_CERT_STORE_READONLY_FLAG = 0x00008000
_CERT_STORE_ADD_ALWAYS = 4

_CERT_KEY_PROV_INFO_PROP_ID = 2
_CERT_KEY_CONTEXT_PROP_ID = 5
_CERT_NCRYPT_KEY_HANDLE_PROP_ID = 78

_CERT_NCRYPT_KEY_SPEC = 0xFFFFFFFF
_CERT_FIND_HASH = 0x00010000

_CRYPT_ACQUIRE_CACHE_FLAG = 0x00000001
_CRYPT_ACQUIRE_SILENT_FLAG = 0x00000040
_CRYPT_ACQUIRE_PREFER_NCRYPT_KEY_FLAG = 0x00020000
_PKCS12_ALWAYS_CNG_KSP = 0x00000200
_PKCS12_NO_PERSIST_KEY = 0x00008000
_BCRYPT_PAD_PKCS1 = 0x00000002

_HP_HASHVAL = 0x0002
_CALG_MAP = {
    "SHA1": 0x00008004,
    "SHA256": 0x0000800C,
    "SHA384": 0x0000800D,
    "SHA512": 0x0000800E,
}

_CERT_TRUST_IS_NOT_TIME_VALID = 0x00000001
_CERT_TRUST_IS_REVOKED = 0x00000004
_CERT_TRUST_IS_NOT_SIGNATURE_VALID = 0x00000008
_CERT_TRUST_IS_NOT_VALID_FOR_USAGE = 0x00000010
_CERT_TRUST_IS_UNTRUSTED_ROOT = 0x00000020
_CERT_TRUST_IS_PARTIAL_CHAIN = 0x00010000
_CERT_CHAIN_REVOCATION_CHECK_CACHE_ONLY = 0x80000000


@dataclass(frozen=True)
class WinCertificateInfo:
    """Metadata and DER bytes for a certificate discovered in a Windows Certificate Store."""

    thumbprint_sha1: str
    subject: str
    issuer: str
    not_before: str
    not_after: str
    has_private_key: bool
    key_algorithm: str
    store_name: str
    der_bytes: bytes


if _IS_WINDOWS:
    _HANDLE = ctypes.c_void_p

    class _CERT_CONTEXT(ctypes.Structure):
        _fields_ = [
            ("dwCertEncodingType", wintypes.DWORD),
            ("pbCertEncoded", ctypes.POINTER(ctypes.c_ubyte)),
            ("cbCertEncoded", wintypes.DWORD),
            ("pCertInfo", ctypes.c_void_p),
            ("hCertStore", _HANDLE),
        ]

    class _CRYPT_DATA_BLOB(ctypes.Structure):
        _fields_ = [
            ("cbData", wintypes.DWORD),
            ("pbData", ctypes.POINTER(ctypes.c_ubyte)),
        ]

    class _BCRYPT_PKCS1_PADDING_INFO(ctypes.Structure):
        _fields_ = [
            ("pszAlgId", wintypes.LPCWSTR),
        ]

    class _CERT_TRUST_STATUS(ctypes.Structure):
        _fields_ = [
            ("dwErrorStatus", wintypes.DWORD),
            ("dwInfoStatus", wintypes.DWORD),
        ]

    class _CERT_USAGE_MATCH(ctypes.Structure):
        _fields_ = [
            ("dwType", wintypes.DWORD),
            ("Usage", ctypes.c_void_p * 2),
        ]

    class _CERT_CHAIN_PARA(ctypes.Structure):
        _fields_ = [
            ("cbSize", wintypes.DWORD),
            ("RequestedUsage", _CERT_USAGE_MATCH),
        ]

    class _CERT_CHAIN_ELEMENT(ctypes.Structure):
        _fields_ = [
            ("cbSize", wintypes.DWORD),
            ("pCertContext", ctypes.POINTER(_CERT_CONTEXT)),
            ("TrustStatus", _CERT_TRUST_STATUS),
            ("pRevocationInfo", ctypes.c_void_p),
            ("pIssuanceUsage", ctypes.c_void_p),
            ("pApplicationUsage", ctypes.c_void_p),
            ("pwszExtendedErrorInfo", wintypes.LPCWSTR),
        ]

    class _CERT_SIMPLE_CHAIN(ctypes.Structure):
        _fields_ = [
            ("cbSize", wintypes.DWORD),
            ("TrustStatus", _CERT_TRUST_STATUS),
            ("cElement", wintypes.DWORD),
            ("rgpElement", ctypes.POINTER(ctypes.POINTER(_CERT_CHAIN_ELEMENT))),
            ("pTrustListInfo", ctypes.c_void_p),
            ("fHasRevocationFreshnessTime", wintypes.BOOL),
            ("dwRevocationFreshnessTime", wintypes.DWORD),
        ]

    class _CERT_CHAIN_CONTEXT(ctypes.Structure):
        _fields_ = [
            ("cbSize", wintypes.DWORD),
            ("TrustStatus", _CERT_TRUST_STATUS),
            ("cChain", wintypes.DWORD),
            ("rgpChain", ctypes.POINTER(ctypes.POINTER(_CERT_SIMPLE_CHAIN))),
            ("cLowerQualityChainContext", wintypes.DWORD),
            ("rgpLowerQualityChainContext", ctypes.c_void_p),
            ("fHasRevocationFreshnessTime", wintypes.BOOL),
            ("dwRevocationFreshnessTime", wintypes.DWORD),
            ("dwCreateFlags", wintypes.DWORD),
            ("ChainId", ctypes.c_byte * 16),
        ]

    class _CERT_CHAIN_ENGINE_CONFIG(ctypes.Structure):
        _fields_ = [
            ("cbSize", wintypes.DWORD),
            ("hRestrictedRoot", _HANDLE),
            ("hRestrictedTrust", _HANDLE),
            ("hRestrictedOther", _HANDLE),
            ("cAdditionalStore", wintypes.DWORD),
            ("rghAdditionalStore", ctypes.POINTER(_HANDLE)),
            ("dwFlags", wintypes.DWORD),
            ("dwUrlRetrievalTimeout", wintypes.DWORD),
            ("MaximumCachedCertificates", wintypes.DWORD),
            ("CycleDetectionModulus", wintypes.DWORD),
            ("hExclusiveRoot", _HANDLE),
            ("hExclusiveTrustedPeople", _HANDLE),
            ("dwExclusiveFlags", wintypes.DWORD),
        ]

    _crypt32 = ctypes.WinDLL("crypt32", use_last_error=True)
    _ncrypt = ctypes.WinDLL("ncrypt", use_last_error=True)
    _advapi32 = ctypes.WinDLL("advapi32", use_last_error=True)

    _crypt32.CertOpenStore.argtypes = [
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.c_void_p,
    ]
    _crypt32.CertOpenStore.restype = _HANDLE

    _crypt32.CertCloseStore.argtypes = [_HANDLE, wintypes.DWORD]
    _crypt32.CertCloseStore.restype = wintypes.BOOL

    _crypt32.CertEnumCertificatesInStore.argtypes = [
        _HANDLE,
        ctypes.POINTER(_CERT_CONTEXT),
    ]
    _crypt32.CertEnumCertificatesInStore.restype = ctypes.POINTER(_CERT_CONTEXT)

    _crypt32.CertFindCertificateInStore.argtypes = [
        _HANDLE,
        wintypes.DWORD,
        wintypes.DWORD,
        wintypes.DWORD,
        ctypes.c_void_p,
        ctypes.POINTER(_CERT_CONTEXT),
    ]
    _crypt32.CertFindCertificateInStore.restype = ctypes.POINTER(_CERT_CONTEXT)

    _crypt32.CertDuplicateCertificateContext.argtypes = [ctypes.POINTER(_CERT_CONTEXT)]
    _crypt32.CertDuplicateCertificateContext.restype = ctypes.POINTER(_CERT_CONTEXT)

    _crypt32.CertFreeCertificateContext.argtypes = [ctypes.POINTER(_CERT_CONTEXT)]
    _crypt32.CertFreeCertificateContext.restype = wintypes.BOOL

    _crypt32.CertCreateCertificateContext.argtypes = [
        wintypes.DWORD,
        ctypes.POINTER(ctypes.c_ubyte),
        wintypes.DWORD,
    ]
    _crypt32.CertCreateCertificateContext.restype = ctypes.POINTER(_CERT_CONTEXT)

    _crypt32.CertAddEncodedCertificateToStore.argtypes = [
        _HANDLE,
        wintypes.DWORD,
        ctypes.POINTER(ctypes.c_ubyte),
        wintypes.DWORD,
        wintypes.DWORD,
        ctypes.c_void_p,
    ]
    _crypt32.CertAddEncodedCertificateToStore.restype = wintypes.BOOL

    _crypt32.CertGetCertificateContextProperty.argtypes = [
        ctypes.POINTER(_CERT_CONTEXT),
        wintypes.DWORD,
        ctypes.c_void_p,
        ctypes.POINTER(wintypes.DWORD),
    ]
    _crypt32.CertGetCertificateContextProperty.restype = wintypes.BOOL

    _crypt32.CryptAcquireCertificatePrivateKey.argtypes = [
        ctypes.POINTER(_CERT_CONTEXT),
        wintypes.DWORD,
        ctypes.c_void_p,
        ctypes.POINTER(_HANDLE),
        ctypes.POINTER(wintypes.DWORD),
        ctypes.POINTER(wintypes.BOOL),
    ]
    _crypt32.CryptAcquireCertificatePrivateKey.restype = wintypes.BOOL

    _crypt32.PFXImportCertStore.argtypes = [
        ctypes.POINTER(_CRYPT_DATA_BLOB),
        wintypes.LPCWSTR,
        wintypes.DWORD,
    ]
    _crypt32.PFXImportCertStore.restype = _HANDLE

    _crypt32.CertCreateCertificateChainEngine.argtypes = [
        ctypes.POINTER(_CERT_CHAIN_ENGINE_CONFIG),
        ctypes.POINTER(_HANDLE),
    ]
    _crypt32.CertCreateCertificateChainEngine.restype = wintypes.BOOL

    _crypt32.CertFreeCertificateChainEngine.argtypes = [_HANDLE]
    _crypt32.CertFreeCertificateChainEngine.restype = None

    _crypt32.CertGetCertificateChain.argtypes = [
        _HANDLE,
        ctypes.POINTER(_CERT_CONTEXT),
        ctypes.c_void_p,
        _HANDLE,
        ctypes.POINTER(_CERT_CHAIN_PARA),
        wintypes.DWORD,
        ctypes.c_void_p,
        ctypes.POINTER(ctypes.POINTER(_CERT_CHAIN_CONTEXT)),
    ]
    _crypt32.CertGetCertificateChain.restype = wintypes.BOOL

    _crypt32.CertFreeCertificateChain.argtypes = [ctypes.POINTER(_CERT_CHAIN_CONTEXT)]
    _crypt32.CertFreeCertificateChain.restype = None

    _ncrypt.NCryptSignHash.argtypes = [
        _HANDLE,
        ctypes.c_void_p,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(wintypes.DWORD),
        wintypes.DWORD,
    ]
    _ncrypt.NCryptSignHash.restype = ctypes.c_long

    _ncrypt.NCryptFreeObject.argtypes = [_HANDLE]
    _ncrypt.NCryptFreeObject.restype = ctypes.c_long

    _advapi32.CryptCreateHash.argtypes = [
        _HANDLE,
        wintypes.DWORD,
        _HANDLE,
        wintypes.DWORD,
        ctypes.POINTER(_HANDLE),
    ]
    _advapi32.CryptCreateHash.restype = wintypes.BOOL

    _advapi32.CryptSetHashParam.argtypes = [
        _HANDLE,
        wintypes.DWORD,
        ctypes.c_void_p,
        wintypes.DWORD,
    ]
    _advapi32.CryptSetHashParam.restype = wintypes.BOOL

    _advapi32.CryptSignHashW.argtypes = [
        _HANDLE,
        wintypes.DWORD,
        wintypes.LPCWSTR,
        wintypes.DWORD,
        ctypes.c_void_p,
        ctypes.POINTER(wintypes.DWORD),
    ]
    _advapi32.CryptSignHashW.restype = wintypes.BOOL

    _advapi32.CryptDestroyHash.argtypes = [_HANDLE]
    _advapi32.CryptDestroyHash.restype = wintypes.BOOL

    _advapi32.CryptReleaseContext.argtypes = [_HANDLE, wintypes.DWORD]
    _advapi32.CryptReleaseContext.restype = wintypes.BOOL


def _key_algorithm_name(cert: x509.Certificate) -> str:
    pub = cert.public_key()
    if isinstance(pub, rsa.RSAPublicKey):
        return "RSA"
    if isinstance(pub, ec.EllipticCurvePublicKey):
        return "ECDSA"
    if isinstance(pub, dsa.DSAPublicKey):
        return "DSA"
    return type(pub).__name__


def _cert_has_private_key_prop(p_cert: Any) -> bool:
    cb = wintypes.DWORD(0)
    for prop_id in (
        _CERT_KEY_PROV_INFO_PROP_ID,
        _CERT_NCRYPT_KEY_HANDLE_PROP_ID,
        _CERT_KEY_CONTEXT_PROP_ID,
    ):
        cb.value = 0
        if _crypt32.CertGetCertificateContextProperty(p_cert, prop_id, None, ctypes.byref(cb)):
            return True
    return False


def _cert_info_from_context(p_cert: Any, store_name: str) -> WinCertificateInfo:
    ctx = p_cert.contents
    der_bytes = bytes(ctypes.string_at(ctx.pbCertEncoded, ctx.cbCertEncoded))
    cert = x509.load_der_x509_certificate(der_bytes)
    thumb = hashlib.sha1(der_bytes).hexdigest().upper()
    return WinCertificateInfo(
        thumbprint_sha1=thumb,
        subject=cert.subject.rfc4514_string(),
        issuer=cert.issuer.rfc4514_string(),
        not_before=cert.not_valid_before_utc.isoformat(),
        not_after=cert.not_valid_after_utc.isoformat(),
        has_private_key=_cert_has_private_key_prop(p_cert),
        key_algorithm=_key_algorithm_name(cert),
        store_name=store_name,
        der_bytes=der_bytes,
    )


def _open_system_store(store_name: str, store_location: str) -> Any:
    loc_flag = (
        _CERT_SYSTEM_STORE_LOCAL_MACHINE
        if store_location.lower() in ("localmachine", "local_machine", "lm")
        else _CERT_SYSTEM_STORE_CURRENT_USER
    )
    flags = loc_flag | _CERT_STORE_OPEN_EXISTING_FLAG | _CERT_STORE_READONLY_FLAG
    h_store = _crypt32.CertOpenStore(
        _CERT_STORE_PROV_SYSTEM_W,
        0,
        None,
        flags,
        ctypes.c_wchar_p(store_name),
    )
    if not h_store:
        err = ctypes.get_last_error()
        raise OSError(err, f"Unable to open Windows certificate store {store_location}\\{store_name}")
    return h_store


def _open_ephemeral_pfx_store(pfx_bytes: bytes, password: str | None) -> Any:
    buf = (ctypes.c_ubyte * max(1, len(pfx_bytes))).from_buffer_copy(pfx_bytes or b"\x00")
    blob = _CRYPT_DATA_BLOB(cbData=len(pfx_bytes), pbData=buf)
    h_store = _crypt32.PFXImportCertStore(
        ctypes.byref(blob),
        "" if password is None else password,
        _PKCS12_NO_PERSIST_KEY | _PKCS12_ALWAYS_CNG_KSP,
    )
    if not h_store:
        err = ctypes.get_last_error()
        raise ValueError(f"PFXImportCertStore failed (WinError {err})")
    return h_store


def list_store_certificates(
    store_name: str = "MY",
    *,
    require_private_key: bool = False,
    store_location: str = "CurrentUser",
    pfx_bytes: bytes | None = None,
    pfx_password: str | None = None,
) -> list[WinCertificateInfo]:
    """Enumerate certificates in a Windows Certificate Store (or ephemeral PFX store)."""
    if not _IS_WINDOWS:
        return []

    if pfx_bytes is not None:
        h_store = _open_ephemeral_pfx_store(pfx_bytes, pfx_password)
        label = "EPHEMERAL_PFX"
    else:
        try:
            h_store = _open_system_store(store_name, store_location)
        except OSError:
            return []
        label = store_name

    items: list[WinCertificateInfo] = []
    p_prev = None
    try:
        while True:
            p_cur = _crypt32.CertEnumCertificatesInStore(h_store, p_prev)
            if not p_cur:
                # CertEnumCertificatesInStore already freed p_prev internally when returning NULL.
                p_prev = None
                break
            p_prev = p_cur
            try:
                info = _cert_info_from_context(p_cur, label)
            except Exception:
                continue
            if require_private_key and not info.has_private_key:
                continue
            items.append(info)
    finally:
        if p_prev:
            _crypt32.CertFreeCertificateContext(p_prev)
        _crypt32.CertCloseStore(h_store, 0)
    return items


def _extract_cert_chain_ders(p_cert: Any, h_additional_store: Any, leaf_der: bytes) -> list[bytes]:
    """Return non-leaf chain certificates for ``p_cert`` via ``CertGetCertificateChain``."""
    p_chain_ctx = ctypes.POINTER(_CERT_CHAIN_CONTEXT)()
    chain_para = _CERT_CHAIN_PARA()
    chain_para.cbSize = ctypes.sizeof(_CERT_CHAIN_PARA)
    ok = _crypt32.CertGetCertificateChain(
        None,
        p_cert,
        None,
        h_additional_store,
        ctypes.byref(chain_para),
        _CERT_CHAIN_REVOCATION_CHECK_CACHE_ONLY,
        None,
        ctypes.byref(p_chain_ctx),
    )
    if not ok or not p_chain_ctx:
        return []
    extras: list[bytes] = []
    try:
        ctx = p_chain_ctx.contents
        if ctx.cChain > 0 and ctx.rgpChain:
            simple = ctx.rgpChain[0].contents
            for idx in range(simple.cElement):
                el = simple.rgpElement[idx].contents
                if el.pCertContext:
                    el_ctx = el.pCertContext.contents
                    el_der = bytes(ctypes.string_at(el_ctx.pbCertEncoded, el_ctx.cbCertEncoded))
                    if el_der != leaf_der and el_der not in extras:
                        extras.append(el_der)
    finally:
        _crypt32.CertFreeCertificateChain(p_chain_ctx)
    return extras


def sign_digest_with_store_cert(
    thumbprint_sha1: str,
    digest_bytes: bytes,
    *,
    hash_alg: str = "SHA256",
    store_name: str = "MY",
    store_location: str = "CurrentUser",
    pfx_bytes: bytes | None = None,
    pfx_password: str | None = None,
) -> tuple[bytes, str, bytes, list[bytes]]:
    """Sign a precomputed hash digest using CNG (`NCryptSignHash`) or CAPI (`CryptSignHashW`).

    Returns ``(signature_bytes, key_algorithm, leaf_der, extra_chain_ders)``.
    For ECDSA keys, returns concatenated IEEE P1363 ``r || s`` bytes as required by XMLDSig.
    """
    if not _IS_WINDOWS:
        raise RuntimeError("Windows Certificate Store signing requires Windows.")

    norm_thumb = "".join(ch for ch in thumbprint_sha1 if ch.isalnum()).upper()
    if len(norm_thumb) != 40:
        raise ValueError(f"Expected 40-hex SHA-1 certificate thumbprint, got {thumbprint_sha1!r}")
    thumb_raw = bytes.fromhex(norm_thumb)
    alg_upper = hash_alg.upper()
    if alg_upper not in _CALG_MAP:
        raise ValueError(f"Unsupported hash algorithm for Windows signing: {hash_alg!r}")

    if pfx_bytes is not None:
        h_store = _open_ephemeral_pfx_store(pfx_bytes, pfx_password)
    else:
        h_store = _open_system_store(store_name, store_location)

    p_enum = None
    p_cert = None
    h_key = _HANDLE()
    key_spec = wintypes.DWORD(0)
    must_free = wintypes.BOOL(False)
    try:
        # Match target thumbprint cleanly; clear p_enum on NULL return because
        # CertEnumCertificatesInStore frees the previous context automatically.
        while True:
            p_next = _crypt32.CertEnumCertificatesInStore(h_store, p_enum)
            if not p_next:
                p_enum = None
                break
            p_enum = p_next
            ctx = p_next.contents
            der_item = bytes(ctypes.string_at(ctx.pbCertEncoded, ctx.cbCertEncoded))
            if hashlib.sha1(der_item).digest() == thumb_raw:
                p_cert = _crypt32.CertDuplicateCertificateContext(p_next)
                _crypt32.CertFreeCertificateContext(p_next)
                p_enum = None
                break

        if not p_cert:
            raise KeyError(f"Certificate {norm_thumb} not found in store {store_name}")

        ctx = p_cert.contents
        leaf_der = bytes(ctypes.string_at(ctx.pbCertEncoded, ctx.cbCertEncoded))
        cert_obj = x509.load_der_x509_certificate(leaf_der)
        key_alg = _key_algorithm_name(cert_obj)

        ok = _crypt32.CryptAcquireCertificatePrivateKey(
            p_cert,
            _CRYPT_ACQUIRE_CACHE_FLAG
            | _CRYPT_ACQUIRE_SILENT_FLAG
            | _CRYPT_ACQUIRE_PREFER_NCRYPT_KEY_FLAG,
            None,
            ctypes.byref(h_key),
            ctypes.byref(key_spec),
            ctypes.byref(must_free),
        )
        if not ok or not h_key.value:
            err = ctypes.get_last_error()
            raise RuntimeError(f"Unable to acquire private key for {norm_thumb} (WinError {err})")

        digest_buf = (ctypes.c_ubyte * len(digest_bytes)).from_buffer_copy(digest_bytes)
        if key_spec.value == _CERT_NCRYPT_KEY_SPEC:
            if key_alg == "RSA":
                pad_info = _BCRYPT_PKCS1_PADDING_INFO(pszAlgId=alg_upper)
                pad_ptr: Any = ctypes.byref(pad_info)
                flags = _BCRYPT_PAD_PKCS1
            else:
                pad_ptr = None
                flags = 0

            cb_sig = wintypes.DWORD(0)
            status = _ncrypt.NCryptSignHash(
                h_key,
                pad_ptr,
                digest_buf,
                len(digest_bytes),
                None,
                0,
                ctypes.byref(cb_sig),
                flags,
            )
            if status != 0 or cb_sig.value <= 0:
                raise RuntimeError(f"NCryptSignHash size query failed: 0x{status & 0xFFFFFFFF:08X}")
            sig_buf = (ctypes.c_ubyte * cb_sig.value)()
            cb_out = wintypes.DWORD(0)
            status = _ncrypt.NCryptSignHash(
                h_key,
                pad_ptr,
                digest_buf,
                len(digest_bytes),
                sig_buf,
                cb_sig.value,
                ctypes.byref(cb_out),
                flags,
            )
            if status != 0:
                raise RuntimeError(f"NCryptSignHash signing failed: 0x{status & 0xFFFFFFFF:08X}")
            sig_bytes = bytes(sig_buf[: cb_out.value])
        else:
            # Legacy CryptoAPI CSP fallback
            h_hash = _HANDLE()
            if not _advapi32.CryptCreateHash(
                h_key, _CALG_MAP[alg_upper], None, 0, ctypes.byref(h_hash)
            ):
                err = ctypes.get_last_error()
                raise RuntimeError(f"CryptCreateHash failed (WinError {err})")
            try:
                if not _advapi32.CryptSetHashParam(h_hash, _HP_HASHVAL, digest_buf, 0):
                    err = ctypes.get_last_error()
                    raise RuntimeError(f"CryptSetHashParam failed (WinError {err})")
                cb_sig = wintypes.DWORD(0)
                if not _advapi32.CryptSignHashW(
                    h_hash, key_spec.value, None, 0, None, ctypes.byref(cb_sig)
                ):
                    err = ctypes.get_last_error()
                    raise RuntimeError(f"CryptSignHashW size query failed (WinError {err})")
                sig_buf = (ctypes.c_ubyte * cb_sig.value)()
                if not _advapi32.CryptSignHashW(
                    h_hash, key_spec.value, None, 0, sig_buf, ctypes.byref(cb_sig)
                ):
                    err = ctypes.get_last_error()
                    raise RuntimeError(f"CryptSignHashW failed (WinError {err})")
                raw_sig = bytes(sig_buf[: cb_sig.value])
                # CryptoAPI returns RSA signatures in little-endian byte order.
                sig_bytes = raw_sig[::-1] if key_alg == "RSA" else raw_sig
            finally:
                _advapi32.CryptDestroyHash(h_hash)

        extras = _extract_cert_chain_ders(p_cert, h_store, leaf_der)
        return sig_bytes, key_alg, leaf_der, extras
    finally:
        if p_enum:
            _crypt32.CertFreeCertificateContext(p_enum)
        if must_free.value and h_key.value:
            if key_spec.value == _CERT_NCRYPT_KEY_SPEC:
                _ncrypt.NCryptFreeObject(h_key)
            else:
                _advapi32.CryptReleaseContext(h_key, 0)
        if p_cert:
            _crypt32.CertFreeCertificateContext(p_cert)
        _crypt32.CertCloseStore(h_store, 0)


def verify_cert_chain_windows(
    cert_der: bytes,
    extra_certs_der: Sequence[bytes] = (),
    *,
    trusted_roots_der: Sequence[bytes] = (),
) -> dict[str, Any]:
    """Validate an X.509 certificate chain via Windows ``CertGetCertificateChain``.

    When ``trusted_roots_der`` is non-empty, builds an isolated in-memory
    ``HCERTCHAINENGINE`` with ``hExclusiveRoot`` so trust can be verified without
    modifying the user's persistent Windows Root store.
    """
    cert = x509.load_der_x509_certificate(cert_der)
    is_self_signed = cert.issuer == cert.subject

    if not _IS_WINDOWS:
        status = "SELF_SIGNED" if is_self_signed else "UNAVAILABLE_NON_WINDOWS"
        return {
            "trusted": False,
            "status": status,
            "error_status": 0,
            "info_status": 0,
            "chain_subjects": [cert.subject.rfc4514_string()],
        }

    h_add_store = _crypt32.CertOpenStore(_CERT_STORE_PROV_MEMORY, 0, None, 0, None)
    if not h_add_store:
        return {
            "trusted": False,
            "status": "TRUST_STORE_INIT_FAILED",
            "error_status": ctypes.get_last_error(),
            "info_status": 0,
            "chain_subjects": [cert.subject.rfc4514_string()],
        }
    h_root_store = None
    h_engine = None
    p_cert = None
    p_chain_ctx = ctypes.POINTER(_CERT_CHAIN_CONTEXT)()
    try:
        for der in extra_certs_der:
            if not der:
                continue
            buf = (ctypes.c_ubyte * len(der)).from_buffer_copy(der)
            _crypt32.CertAddEncodedCertificateToStore(
                h_add_store, _CERT_ENCODING, buf, len(der), _CERT_STORE_ADD_ALWAYS, None
            )

        if trusted_roots_der:
            h_root_store = _crypt32.CertOpenStore(_CERT_STORE_PROV_MEMORY, 0, None, 0, None)
            if not h_root_store:
                return {
                    "trusted": False,
                    "status": "CHAIN_ENGINE_INIT_FAILED",
                    "error_status": ctypes.get_last_error(),
                    "info_status": 0,
                    "chain_subjects": [cert.subject.rfc4514_string()],
                }
            for root_der in trusted_roots_der:
                if not root_der:
                    continue
                rbuf = (ctypes.c_ubyte * len(root_der)).from_buffer_copy(root_der)
                _crypt32.CertAddEncodedCertificateToStore(
                    h_root_store,
                    _CERT_ENCODING,
                    rbuf,
                    len(root_der),
                    _CERT_STORE_ADD_ALWAYS,
                    None,
                )
            add_arr = (_HANDLE * 1)(h_add_store)
            cfg = _CERT_CHAIN_ENGINE_CONFIG()
            cfg.cbSize = ctypes.sizeof(_CERT_CHAIN_ENGINE_CONFIG)
            cfg.cAdditionalStore = 1
            cfg.rghAdditionalStore = add_arr
            cfg.hExclusiveRoot = h_root_store
            engine_out = _HANDLE()
            if not _crypt32.CertCreateCertificateChainEngine(
                ctypes.byref(cfg), ctypes.byref(engine_out)
            ) or not engine_out.value:
                return {
                    "trusted": False,
                    "status": "CHAIN_ENGINE_INIT_FAILED",
                    "error_status": ctypes.get_last_error(),
                    "info_status": 0,
                    "chain_subjects": [cert.subject.rfc4514_string()],
                }
            h_engine = engine_out

        leaf_buf = (ctypes.c_ubyte * len(cert_der)).from_buffer_copy(cert_der)
        p_cert = _crypt32.CertCreateCertificateContext(
            _CERT_ENCODING, leaf_buf, len(cert_der)
        )
        if not p_cert:
            raise ValueError("CertCreateCertificateContext failed for certificate DER bytes")

        chain_para = _CERT_CHAIN_PARA()
        chain_para.cbSize = ctypes.sizeof(_CERT_CHAIN_PARA)
        ok = _crypt32.CertGetCertificateChain(
            h_engine,
            p_cert,
            None,
            h_add_store,
            ctypes.byref(chain_para),
            _CERT_CHAIN_REVOCATION_CHECK_CACHE_ONLY,
            None,
            ctypes.byref(p_chain_ctx),
        )
        if not ok or not p_chain_ctx:
            err = ctypes.get_last_error()
            return {
                "trusted": False,
                "status": "SELF_SIGNED" if is_self_signed else f"CHAIN_ERROR_{err}",
                "error_status": err,
                "info_status": 0,
                "chain_subjects": [cert.subject.rfc4514_string()],
            }

        ctx = p_chain_ctx.contents
        err_status = int(ctx.TrustStatus.dwErrorStatus)
        info_status = int(ctx.TrustStatus.dwInfoStatus)

        chain_subjects: list[str] = []
        if ctx.cChain > 0 and ctx.rgpChain:
            simple = ctx.rgpChain[0].contents
            for idx in range(simple.cElement):
                el = simple.rgpElement[idx].contents
                if el.pCertContext:
                    el_ctx = el.pCertContext.contents
                    el_der = bytes(ctypes.string_at(el_ctx.pbCertEncoded, el_ctx.cbCertEncoded))
                    try:
                        chain_subjects.append(
                            x509.load_der_x509_certificate(el_der).subject.rfc4514_string()
                        )
                    except Exception:
                        pass

        # Ignore offline-cache revocation unknown bit unless strict online CRL is required,
        # while strictly honoring EXPIRED, REVOKED, SIGNATURE_INVALID, UNTRUSTED_ROOT, PARTIAL_CHAIN.
        if err_status & _CERT_TRUST_IS_REVOKED:
            status_label = "REVOKED"
            trusted = False
        elif err_status & _CERT_TRUST_IS_NOT_TIME_VALID:
            status_label = "EXPIRED"
            trusted = False
        elif err_status & _CERT_TRUST_IS_NOT_SIGNATURE_VALID:
            status_label = "INVALID_CHAIN_SIGNATURE"
            trusted = False
        elif (err_status & _CERT_TRUST_IS_UNTRUSTED_ROOT) or (
            err_status & _CERT_TRUST_IS_PARTIAL_CHAIN
        ):
            status_label = "SELF_SIGNED" if is_self_signed and not trusted_roots_der else "UNTRUSTED_ROOT"
            trusted = False
        elif err_status == 0:
            status_label = "TRUSTED_CA"
            trusted = True
        else:
            status_label = f"UNTRUSTED_0x{err_status:X}"
            trusted = False

        return {
            "trusted": trusted,
            "status": status_label,
            "error_status": err_status,
            "info_status": info_status,
            "chain_subjects": chain_subjects or [cert.subject.rfc4514_string()],
        }
    finally:
        if p_chain_ctx:
            _crypt32.CertFreeCertificateChain(p_chain_ctx)
        if p_cert:
            _crypt32.CertFreeCertificateContext(p_cert)
        if h_engine:
            _crypt32.CertFreeCertificateChainEngine(h_engine)
        if h_root_store:
            _crypt32.CertCloseStore(h_root_store, 0)
        if h_add_store:
            _crypt32.CertCloseStore(h_add_store, 0)


__all__ = [
    "WinCertificateInfo",
    "list_store_certificates",
    "sign_digest_with_store_cert",
    "verify_cert_chain_windows",
]
