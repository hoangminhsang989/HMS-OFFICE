"""OOXML _xmlsignatures/ XMLDSig signing and verification (RSA/ECDSA, PKCS#12, Windows CA Store, Office RelationshipTransform & Exc-C14N)."""

from __future__ import annotations

import base64
from datetime import datetime, timedelta, timezone
import hashlib
import io
from pathlib import Path
import re
from typing import Any, Callable, Sequence
from xml.dom import minidom
import xml.etree.ElementTree as ET
import zipfile

from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import ec, padding, rsa, utils
from cryptography.hazmat.primitives.serialization import pkcs12
from cryptography.x509.oid import ExtendedKeyUsageOID, NameOID

from hms_excel.security.win_certstore import (
    sign_digest_with_store_cert,
    verify_cert_chain_windows,
)

_NS_DSIG = "http://www.w3.org/2000/09/xmldsig#"
_NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
_NS_MDSSI = "http://schemas.openxmlformats.org/package/2006/digital-signature"
_NS_OFFICE_DIGSIG = "http://schemas.microsoft.com/office/2006/digsig"
_NS_EXC_C14N = "http://www.w3.org/2001/10/xml-exc-c14n#"

_REL_DSIG_ORIGIN = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin"
_REL_DSIG_SIG = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature"
_CT_DSIG_ORIGIN = "application/vnd.openxmlformats-package.digital-signature-origin"
_CT_DSIG_XML = "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"

_ALG_C14N = "http://www.w3.org/TR/2001/REC-xml-c14n-20010315"
_ALG_C14N_COMMENTS = "http://www.w3.org/TR/2001/REC-xml-c14n-20010315#WithComments"
_ALG_EXC_C14N = "http://www.w3.org/2001/10/xml-exc-c14n#"
_ALG_EXC_C14N_COMMENTS = "http://www.w3.org/2001/10/xml-exc-c14n#WithComments"
_ALG_REL_TRANSFORM = "http://schemas.openxmlformats.org/package/2006/RelationshipTransform"

_ALG_RSA_SHA256 = "http://www.w3.org/2001/04/xmldsig-more#rsa-sha256"
_ALG_RSA_SHA384 = "http://www.w3.org/2001/04/xmldsig-more#rsa-sha384"
_ALG_RSA_SHA512 = "http://www.w3.org/2001/04/xmldsig-more#rsa-sha512"
_ALG_RSA_SHA1 = "http://www.w3.org/2000/09/xmldsig#rsa-sha1"

_ALG_ECDSA_SHA256 = "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha256"
_ALG_ECDSA_SHA384 = "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha384"
_ALG_ECDSA_SHA512 = "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha512"
_ALG_ECDSA_SHA1 = "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha1"

_ALG_SHA256 = "http://www.w3.org/2001/04/xmlenc#sha256"
_ALG_SHA384 = "http://www.w3.org/2001/04/xmldsig-more#sha384"
_ALG_SHA512 = "http://www.w3.org/2001/04/xmlenc#sha512"
_ALG_SHA1 = "http://www.w3.org/2000/09/xmldsig#sha1"

_SIGNATURE_ALGS: dict[str, tuple[str, Any, str]] = {
    _ALG_RSA_SHA256: ("RSA", hashes.SHA256, "SHA256"),
    _ALG_RSA_SHA384: ("RSA", hashes.SHA384, "SHA384"),
    _ALG_RSA_SHA512: ("RSA", hashes.SHA512, "SHA512"),
    _ALG_RSA_SHA1: ("RSA", hashes.SHA1, "SHA1"),
    _ALG_ECDSA_SHA256: ("ECDSA", hashes.SHA256, "SHA256"),
    _ALG_ECDSA_SHA384: ("ECDSA", hashes.SHA384, "SHA384"),
    _ALG_ECDSA_SHA512: ("ECDSA", hashes.SHA512, "SHA512"),
    _ALG_ECDSA_SHA1: ("ECDSA", hashes.SHA1, "SHA1"),
}

_DIGEST_HASH_MODS: dict[str, Any] = {
    _ALG_SHA256: hashlib.sha256,
    _ALG_SHA384: hashlib.sha384,
    _ALG_SHA512: hashlib.sha512,
    _ALG_SHA1: hashlib.sha1,
}

_DIGEST_URI_BY_NAME: dict[str, str] = {
    "sha256": _ALG_SHA256,
    "sha384": _ALG_SHA384,
    "sha512": _ALG_SHA512,
    "sha1": _ALG_SHA1,
}

_SIGN_URI_BY_KEY_AND_HASH: dict[tuple[str, str], str] = {
    ("RSA", "sha256"): _ALG_RSA_SHA256,
    ("RSA", "sha384"): _ALG_RSA_SHA384,
    ("RSA", "sha512"): _ALG_RSA_SHA512,
    ("RSA", "sha1"): _ALG_RSA_SHA1,
    ("ECDSA", "sha256"): _ALG_ECDSA_SHA256,
    ("ECDSA", "sha384"): _ALG_ECDSA_SHA384,
    ("ECDSA", "sha512"): _ALG_ECDSA_SHA512,
    ("ECDSA", "sha1"): _ALG_ECDSA_SHA1,
}


def generate_self_signed_certificate(
    common_name: str = "HMS-ECELL Signer",
    org_name: str = "HMS Engineering",
    valid_days: int = 365,
) -> tuple[bytes, bytes]:
    """Generate a fresh 2048-bit RSA private key and X.509 v3 certificate in PEM format."""
    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    now = datetime.now(timezone.utc)
    subject = issuer = x509.Name(
        [
            x509.NameAttribute(NameOID.COMMON_NAME, common_name),
            x509.NameAttribute(NameOID.ORGANIZATION_NAME, org_name),
        ]
    )
    cert = (
        x509.CertificateBuilder()
        .subject_name(subject)
        .issuer_name(issuer)
        .public_key(key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - timedelta(minutes=5))
        .not_valid_after(now + timedelta(days=valid_days))
        .add_extension(x509.BasicConstraints(ca=False, path_length=None), critical=True)
        .add_extension(
            x509.KeyUsage(
                digital_signature=True,
                content_commitment=True,
                key_encipherment=False,
                data_encipherment=False,
                key_agreement=False,
                key_cert_sign=False,
                crl_sign=False,
                encipher_only=False,
                decipher_only=False,
            ),
            critical=True,
        )
        .add_extension(
            x509.ExtendedKeyUsage([ExtendedKeyUsageOID.CODE_SIGNING]),
            critical=False,
        )
        .sign(key, hashes.SHA256())
    )
    cert_pem = cert.public_bytes(serialization.Encoding.PEM)
    key_pem = key.private_bytes(
        encoding=serialization.Encoding.PEM,
        format=serialization.PrivateFormat.PKCS8,
        encryption_algorithm=serialization.NoEncryption(),
    )
    return cert_pem, key_pem


def load_pkcs12_credentials(
    pfx_source: bytes | str | Path,
    password: str | bytes | None = None,
) -> tuple[Any, x509.Certificate, list[x509.Certificate]]:
    """Load private key, signing leaf certificate, and CA chain from a ``.pfx``/``.p12`` bundle."""
    if isinstance(pfx_source, (str, Path)):
        raw_pfx = Path(pfx_source).read_bytes()
    else:
        raw_pfx = bytes(pfx_source)

    pw_bytes: bytes | None
    if password is None:
        pw_bytes = None
    elif isinstance(password, bytes):
        pw_bytes = password
    else:
        pw_bytes = password.encode("utf-8")

    try:
        key, cert, additional = pkcs12.load_key_and_certificates(raw_pfx, pw_bytes)
    except ValueError as exc:
        if pw_bytes == b"":
            key, cert, additional = pkcs12.load_key_and_certificates(raw_pfx, None)
        elif pw_bytes is None:
            try:
                key, cert, additional = pkcs12.load_key_and_certificates(raw_pfx, b"")
            except ValueError:
                raise exc
        else:
            raise exc

    if key is None or cert is None:
        raise ValueError("PKCS#12 archive does not contain a private key and certificate.")
    return key, cert, list(additional or [])


def _parse_content_types(raw_ct: bytes) -> tuple[dict[str, str], dict[str, str]]:
    defaults: dict[str, str] = {}
    overrides: dict[str, str] = {}
    root = ET.fromstring(raw_ct)
    for elem in root:
        tag = elem.tag.split("}")[-1]
        if tag == "Default":
            ext = (elem.attrib.get("Extension") or "").lower()
            ct = elem.attrib.get("ContentType") or ""
            if ext and ct:
                defaults[ext] = ct
        elif tag == "Override":
            pn = "/" + (elem.attrib.get("PartName") or "").lstrip("/")
            ct = elem.attrib.get("ContentType") or ""
            if pn != "/" and ct:
                overrides[pn] = ct
    return defaults, overrides


def _content_type_for_part(
    part_name: str,
    defaults: dict[str, str],
    overrides: dict[str, str],
) -> str:
    uri = "/" + part_name.lstrip("/")
    if uri in overrides:
        return overrides[uri]
    ext = part_name.rsplit(".", 1)[-1].lower() if "." in part_name else ""
    return defaults.get(ext, "application/xml")


def _update_content_types_for_signatures(
    raw_ct: bytes,
    sig_parts: list[str],
    *,
    preserve_existing: bool = False,
) -> bytes:
    ET.register_namespace("", _NS_CT)
    root = ET.fromstring(raw_ct)
    has_sigs_default = any(
        elem.tag.endswith("Default") and (elem.attrib.get("Extension") or "").lower() == "sigs"
        for elem in root
    )
    if not has_sigs_default:
        d_el = ET.SubElement(root, f"{{{_NS_CT}}}Default")
        d_el.set("Extension", "sigs")
        d_el.set("ContentType", _CT_DSIG_ORIGIN)

    if not preserve_existing:
        for elem in list(root):
            if elem.tag.endswith("Override"):
                pn = "/" + (elem.attrib.get("PartName") or "").lstrip("/").lower()
                if pn.startswith("/_xmlsignatures/"):
                    root.remove(elem)

    existing_overrides = {
        "/" + (elem.attrib.get("PartName") or "").lstrip("/").lower()
        for elem in root
        if elem.tag.endswith("Override")
    }
    for sp in sig_parts:
        pn = "/" + sp.lstrip("/")
        if pn.lower() not in existing_overrides:
            o_el = ET.SubElement(root, f"{{{_NS_CT}}}Override")
            o_el.set("PartName", pn)
            o_el.set("ContentType", _CT_DSIG_XML)
            existing_overrides.add(pn.lower())
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + ET.tostring(
        root, encoding="utf-8"
    )


def _update_root_rels_for_signatures(raw_rels: bytes) -> bytes:
    ET.register_namespace("", _NS_PKG_REL)
    root = ET.fromstring(raw_rels)
    has_origin = any(
        elem.attrib.get("Type") == _REL_DSIG_ORIGIN
        for elem in root
        if elem.tag.endswith("Relationship")
    )
    if not has_origin:
        max_id = 0
        for elem in root:
            rid = elem.attrib.get("Id") or ""
            if rid.startswith("rId") and rid[3:].isdigit():
                max_id = max(max_id, int(rid[3:]))
        rel_el = ET.SubElement(root, f"{{{_NS_PKG_REL}}}Relationship")
        rel_el.set("Id", f"rId{max_id + 1}")
        rel_el.set("Type", _REL_DSIG_ORIGIN)
        rel_el.set("Target", "_xmlsignatures/origin.sigs")
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + ET.tostring(
        root, encoding="utf-8"
    )


def _update_origin_rels(existing_raw: bytes | None, sig_filename: str, *, append: bool) -> bytes:
    ET.register_namespace("", _NS_PKG_REL)
    if append and existing_raw:
        root = ET.fromstring(existing_raw)
        max_id = 0
        already = False
        for elem in root:
            rid = elem.attrib.get("Id") or ""
            if rid.startswith("rId") and rid[3:].isdigit():
                max_id = max(max_id, int(rid[3:]))
            if (elem.attrib.get("Target") or "").lower() == sig_filename.lower():
                already = True
        if not already:
            rel_el = ET.SubElement(root, f"{{{_NS_PKG_REL}}}Relationship")
            rel_el.set("Id", f"rId{max_id + 1}")
            rel_el.set("Type", _REL_DSIG_SIG)
            rel_el.set("Target", sig_filename)
        return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + ET.tostring(
            root, encoding="utf-8"
        )
    return (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{_NS_PKG_REL}">'
        f'<Relationship Id="rId1" Type="{_REL_DSIG_SIG}" Target="{sig_filename}"/>'
        f"</Relationships>"
    ).encode("utf-8")


# ---------------------------------------------------------------------------
# W3C Inclusive C14N 1.0, Exclusive C14N 1.0, and ECMA-376 RelationshipTransform
# ---------------------------------------------------------------------------


def _escape_c14n_text(text: str) -> str:
    return (
        text.replace("\r\n", "\n")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace("\r", "&#xD;")
    )


def _escape_c14n_attr(val: str) -> str:
    return (
        val.replace("\r\n", "\n")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace('"', "&quot;")
        .replace("\t", "&#x9;")
        .replace("\n", "&#xA;")
        .replace("\r", "&#xD;")
    )


def _dom_own_xmlns(elem: minidom.Element) -> dict[str, str]:
    decls: dict[str, str] = {}
    attrs = elem.attributes
    if not attrs:
        return decls
    for idx in range(attrs.length):
        attr = attrs.item(idx)
        name = attr.name
        if name == "xmlns":
            decls[""] = attr.value
        elif name.startswith("xmlns:"):
            decls[name.split(":", 1)[1]] = attr.value
    return decls


def _ancestor_in_scope_ns(node: minidom.Node) -> dict[str, str]:
    chain: list[minidom.Element] = []
    cur = node.parentNode
    while cur is not None and cur.nodeType == cur.ELEMENT_NODE:
        chain.append(cur)
        cur = cur.parentNode
    in_scope: dict[str, str] = {}
    for anc in reversed(chain):
        in_scope.update(_dom_own_xmlns(anc))
    return in_scope


def _canonicalize_dom_node(
    elem: minidom.Element,
    *,
    exclusive: bool = False,
    inclusive_prefixes: set[str] | None = None,
    with_comments: bool = False,
    in_scope_ns: dict[str, str] | None = None,
    rendered_ns: dict[str, str] | None = None,
) -> bytes:
    """Serialize a ``minidom.Element`` subtree per W3C C14N 1.0 or Exclusive C14N 1.0."""
    inc_set = inclusive_prefixes or set()
    parent_in_scope = dict(in_scope_ns or {})
    parent_rendered = dict(rendered_ns or {})

    def _render_element(
        node: minidom.Element,
        cur_parent_in_scope: dict[str, str],
        cur_parent_rendered: dict[str, str],
    ) -> str:
        own_ns = _dom_own_xmlns(node)
        cur_in_scope = {**cur_parent_in_scope, **own_ns}
        tag_pfx = node.tagName.split(":", 1)[0] if ":" in node.tagName else ""

        non_ns_attrs: list[tuple[str, str, str, str, str]] = []
        attrs = node.attributes
        if attrs:
            for idx in range(attrs.length):
                attr = attrs.item(idx)
                aname = attr.name
                if aname == "xmlns" or aname.startswith("xmlns:"):
                    continue
                if ":" in aname:
                    apfx, alocal = aname.split(":", 1)
                    ns_uri = (
                        "http://www.w3.org/XML/1998/namespace"
                        if apfx == "xml"
                        else cur_in_scope.get(apfx, "")
                    )
                else:
                    apfx, alocal, ns_uri = "", aname, ""
                non_ns_attrs.append((ns_uri, alocal, apfx, aname, attr.value))

        emit_ns: dict[str, str] = {}
        if exclusive:
            visibly_used: set[str] = {tag_pfx}
            for _ns_uri, _alocal, apfx, _aname, _aval in non_ns_attrs:
                if apfx and apfx != "xml":
                    visibly_used.add(apfx)
            candidates = visibly_used | (inc_set & set(cur_in_scope.keys()))
            for pfx in candidates:
                if pfx == "xml":
                    continue
                uri = cur_in_scope.get(pfx, "")
                if pfx == "":
                    prev_rendered = cur_parent_rendered.get("", "")
                    if uri and prev_rendered != uri:
                        emit_ns[""] = uri
                    elif uri == "" and prev_rendered != "" and (tag_pfx == "" or "" in inc_set):
                        emit_ns[""] = ""
                else:
                    if uri and cur_parent_rendered.get(pfx) != uri:
                        emit_ns[pfx] = uri
        else:
            for pfx, uri in cur_in_scope.items():
                if pfx == "xml":
                    continue
                if pfx == "":
                    prev_rendered = cur_parent_rendered.get("", "")
                    if uri and prev_rendered != uri:
                        emit_ns[""] = uri
                    elif uri == "" and prev_rendered != "":
                        emit_ns[""] = ""
                else:
                    if uri and cur_parent_rendered.get(pfx) != uri:
                        emit_ns[pfx] = uri

        next_rendered = dict(cur_parent_rendered)
        for pfx, uri in emit_ns.items():
            if pfx == "" and uri == "":
                next_rendered.pop("", None)
            else:
                next_rendered[pfx] = uri

        ns_parts = []
        for pfx in sorted(emit_ns.keys()):
            uri = emit_ns[pfx]
            if pfx == "":
                ns_parts.append(f' xmlns="{_escape_c14n_attr(uri)}"')
            else:
                ns_parts.append(f' xmlns:{pfx}="{_escape_c14n_attr(uri)}"')

        non_ns_attrs.sort(key=lambda item: (item[0], item[1]))
        attr_parts = [
            f' {aname}="{_escape_c14n_attr(aval)}"'
            for _ns_uri, _alocal, _apfx, aname, aval in non_ns_attrs
        ]

        out = [f"<{node.tagName}{''.join(ns_parts)}{''.join(attr_parts)}>"]
        for child in node.childNodes:
            ntype = child.nodeType
            if ntype == child.ELEMENT_NODE:
                out.append(_render_element(child, cur_in_scope, next_rendered))
            elif ntype in (child.TEXT_NODE, child.CDATA_SECTION_NODE):
                out.append(_escape_c14n_text(child.data))
            elif ntype == child.COMMENT_NODE and with_comments:
                out.append(f"<!--{child.data}-->")
            elif ntype == child.PROCESSING_INSTRUCTION_NODE:
                pdata = child.data
                out.append(f"<?{child.target} {pdata}?>" if pdata else f"<?{child.target}?>")
        out.append(f"</{node.tagName}>")
        return "".join(out)

    return _render_element(elem, parent_in_scope, parent_rendered).encode("utf-8")


def _extract_inclusive_prefixes(transform_el: ET.Element | None) -> set[str]:
    if transform_el is None:
        return set()
    prefixes: set[str] = set()
    for sub in transform_el.iter():
        if sub.tag.split("}")[-1] == "InclusiveNamespaces":
            plist = sub.attrib.get("PrefixList", "")
            for tok in plist.split():
                prefixes.add("" if tok == "#default" else tok)
    return prefixes


def _c14n_from_dom(
    target: minidom.Element,
    alg: str,
    transform_el: ET.Element | None = None,
) -> bytes:
    with_comments = alg in (_ALG_C14N_COMMENTS, _ALG_EXC_C14N_COMMENTS)
    exclusive = alg in (_ALG_EXC_C14N, _ALG_EXC_C14N_COMMENTS)
    inc_prefixes = _extract_inclusive_prefixes(transform_el) if exclusive else set()
    return _canonicalize_dom_node(
        target,
        exclusive=exclusive,
        inclusive_prefixes=inc_prefixes,
        with_comments=with_comments,
        in_scope_ns=_ancestor_in_scope_ns(target),
        rendered_ns={},
    )


def _find_dom_element_by_id(doc: minidom.Document, target_id: str) -> minidom.Element | None:
    def _walk(node: minidom.Node) -> minidom.Element | None:
        if node.nodeType == node.ELEMENT_NODE:
            attrs = node.attributes
            if attrs:
                for idx in range(attrs.length):
                    attr = attrs.item(idx)
                    local = attr.name.split(":", 1)[-1]
                    if local.lower() == "id" and attr.value == target_id:
                        return node
            for ch in node.childNodes:
                hit = _walk(ch)
                if hit is not None:
                    return hit
        return None

    return _walk(doc.documentElement)


def _apply_relationship_transform(rels_bytes: bytes, transform_el: ET.Element) -> bytes:
    """Apply ECMA-376 Part 2 §13.2.4.24 RelationshipTransform to a ``.rels`` XML stream."""
    source_ids: set[str] = set()
    source_types: set[str] = set()
    for child in transform_el:
        local = child.tag.split("}")[-1]
        if local == "RelationshipReference":
            sid = child.attrib.get("SourceId")
            if sid:
                source_ids.add(sid)
        elif local == "RelationshipsGroupReference":
            stype = child.attrib.get("SourceType")
            if stype:
                source_types.add(stype)

    rel_root = ET.fromstring(rels_bytes)
    kept: list[ET.Element] = []
    for rel in rel_root:
        if rel.tag.split("}")[-1] != "Relationship":
            continue
        rid = rel.attrib.get("Id", "")
        rtype = rel.attrib.get("Type", "")
        if rid in source_ids or rtype in source_types:
            new_rel = ET.Element(f"{{{_NS_PKG_REL}}}Relationship")
            for k, v in rel.attrib.items():
                new_rel.set(k, v)
            if "TargetMode" not in new_rel.attrib:
                new_rel.set("TargetMode", "Internal")
            kept.append(new_rel)

    kept.sort(key=lambda el: el.attrib.get("Id", ""))
    doc = minidom.getDOMImplementation().createDocument(_NS_PKG_REL, "Relationships", None)
    doc_root = doc.documentElement
    doc_root.setAttribute("xmlns", _NS_PKG_REL)
    for el in kept:
        r_node = doc.createElement("Relationship")
        for k, v in el.attrib.items():
            r_node.setAttribute(k, v)
        doc_root.appendChild(r_node)
    return _canonicalize_dom_node(doc_root, exclusive=False)


def _apply_reference_transforms(
    payload_bytes: bytes,
    transforms: list[ET.Element],
) -> bytes:
    cur = payload_bytes
    for idx, tr in enumerate(transforms):
        alg = tr.attrib.get("Algorithm", "")
        if alg == _ALG_REL_TRANSFORM:
            cur = _apply_relationship_transform(cur, tr)
            continue
        if alg in (_ALG_C14N, _ALG_C14N_COMMENTS, _ALG_EXC_C14N, _ALG_EXC_C14N_COMMENTS):
            # After RelationshipTransform, cur is already normalized Relationships XML.
            dom = minidom.parseString(cur)
            cur = _c14n_from_dom(dom.documentElement, alg, tr)
            continue
        raise ValueError(f"Unsupported Reference Transform algorithm at index {idx}: {alg!r}")
    return cur


def _ecdsa_raw_to_der(raw_sig: bytes, key_bits: int) -> bytes:
    coord_len = (key_bits + 7) // 8
    if len(raw_sig) != 2 * coord_len:
        # Attempt parsing as already-DER (strict check) before rejecting
        utils.decode_dss_signature(raw_sig)
        return raw_sig
    r = int.from_bytes(raw_sig[:coord_len], "big")
    s = int.from_bytes(raw_sig[coord_len:], "big")
    return utils.encode_dss_signature(r, s)


def _ecdsa_der_to_raw(der_sig: bytes, key_bits: int) -> bytes:
    coord_len = (key_bits + 7) // 8
    r, s = utils.decode_dss_signature(der_sig)
    return r.to_bytes(coord_len, "big") + s.to_bytes(coord_len, "big")


def sign_xlsx_bytes(
    xlsx_bytes: bytes,
    *,
    cert_pem: bytes | None = None,
    key_pem: bytes | None = None,
    signer_name: str = "HMS-ECELL Signer",
    cert_der: bytes | None = None,
    extra_certs_der: Sequence[bytes] = (),
    pfx_bytes: bytes | None = None,
    pfx_path: str | Path | None = None,
    pfx_password: str | bytes | None = None,
    store_thumbprint: str | None = None,
    store_name: str = "MY",
    store_location: str = "CurrentUser",
    signer_fn: Callable[[bytes, str], bytes] | None = None,
    algorithm: str = "sha256",
    append: bool = False,
    office_compatible: bool = True,
) -> tuple[bytes, dict[str, Any]]:
    """Sign an OOXML ``.xlsx``/``.xlsm`` ZIP package under ``_xmlsignatures/``.

    Supports quick self-signed keys, PKCS#12 ``.pfx``/``.p12`` archives (RSA or ECDSA),
    Windows Certificate Store keys via CNG/CryptoAPI, and co-signing (``append=True``).
    """
    hash_name = algorithm.lower().strip()
    if hash_name not in _DIGEST_URI_BY_NAME:
        raise ValueError(f"Unsupported hash algorithm: {algorithm!r}")
    digest_uri = _DIGEST_URI_BY_NAME[hash_name]
    hashlib_fn = {"sha256": hashlib.sha256, "sha384": hashlib.sha384, "sha512": hashlib.sha512, "sha1": hashlib.sha1}[hash_name]

    chain_ders: list[bytes] = list(extra_certs_der)
    private_key: Any = None
    leaf_der: bytes

    if pfx_path is not None and pfx_bytes is None:
        pfx_bytes = Path(pfx_path).read_bytes()

    if store_thumbprint is not None:
        if cert_der is not None:
            leaf_der = cert_der
        else:
            # Leaf & chain will be returned directly when calling sign_digest_with_store_cert;
            # preview cert via list_store_certificates only if needed, or obtain after digest.
            leaf_der = b""
        key_alg_kind = "RSA"
        if cert_der is not None:
            cert_preview = x509.load_der_x509_certificate(cert_der)
            key_alg_kind = "ECDSA" if isinstance(cert_preview.public_key(), ec.EllipticCurvePublicKey) else "RSA"
    elif pfx_bytes is not None:
        private_key, cert_obj, extra_chain = load_pkcs12_credentials(pfx_bytes, pfx_password)
        leaf_der = cert_obj.public_bytes(serialization.Encoding.DER)
        for ch_cert in extra_chain:
            ch_der = ch_cert.public_bytes(serialization.Encoding.DER)
            if ch_der != leaf_der and ch_der not in chain_ders:
                chain_ders.append(ch_der)
        key_alg_kind = "ECDSA" if isinstance(cert_obj.public_key(), ec.EllipticCurvePublicKey) else "RSA"
    elif cert_der is not None:
        cert_obj = x509.load_der_x509_certificate(cert_der)
        leaf_der = cert_der
        if key_pem is not None:
            private_key = serialization.load_pem_private_key(key_pem, password=None)
        elif signer_fn is None:
            raise ValueError("Providing cert_der requires key_pem or signer_fn.")
        key_alg_kind = "ECDSA" if isinstance(cert_obj.public_key(), ec.EllipticCurvePublicKey) else "RSA"
    else:
        if cert_pem is None or key_pem is None:
            cert_pem, key_pem = generate_self_signed_certificate(common_name=signer_name)
        cert_obj = x509.load_pem_x509_certificate(cert_pem)
        leaf_der = cert_obj.public_bytes(serialization.Encoding.DER)
        private_key = serialization.load_pem_private_key(key_pem, password=None)
        key_alg_kind = "ECDSA" if isinstance(cert_obj.public_key(), ec.EllipticCurvePublicKey) else "RSA"

    # If store_thumbprint was given without cert_der, detect algorithm from store/PFX first
    if store_thumbprint is not None and not leaf_der:
        from hms_excel.security.win_certstore import list_store_certificates

        norm_t = "".join(c for c in store_thumbprint if c.isalnum()).upper()
        found_infos = [
            c
            for c in list_store_certificates(
                store_name=store_name,
                store_location=store_location,
                pfx_bytes=pfx_bytes,
                pfx_password=pfx_password.decode("utf-8") if isinstance(pfx_password, bytes) else pfx_password,
            )
            if c.thumbprint_sha1 == norm_t
        ]
        if found_infos:
            leaf_der = found_infos[0].der_bytes
            key_alg_kind = "ECDSA" if found_infos[0].key_algorithm == "ECDSA" else "RSA"
        else:
            raise KeyError(f"Certificate {norm_t} not found in store {store_name}")

    cert_obj = x509.load_der_x509_certificate(leaf_der)
    sig_alg_uri = _SIGN_URI_BY_KEY_AND_HASH[(key_alg_kind, hash_name)]

    entries: dict[str, bytes] = {}
    order: list[str] = []
    existing_sig_nums: list[int] = []
    existing_sig_parts: list[str] = []
    existing_origin_rels: bytes | None = None

    with zipfile.ZipFile(io.BytesIO(xlsx_bytes), "r") as zin:
        for info in zin.infolist():
            norm = info.filename.replace("\\", "/")
            lower_norm = norm.lower()
            if lower_norm.startswith("_xmlsignatures/"):
                if append:
                    order.append(norm)
                    entries[norm] = zin.read(info.filename)
                    m = re.match(r"^_xmlsignatures/sig(\d+)\.xml$", lower_norm)
                    if m:
                        existing_sig_nums.append(int(m.group(1)))
                        existing_sig_parts.append(norm)
                    elif lower_norm == "_xmlsignatures/_rels/origin.sigs.rels":
                        existing_origin_rels = entries[norm]
                continue
            order.append(norm)
            entries[norm] = zin.read(info.filename)

    next_idx = (max(existing_sig_nums) + 1) if (append and existing_sig_nums) else 1
    sig_filename = f"sig{next_idx}.xml"
    sig_part_path = f"_xmlsignatures/{sig_filename}"

    defaults, overrides = _parse_content_types(entries["[Content_Types].xml"])

    content_parts = [
        p
        for p in order
        if p.lower() not in ("[content_types].xml", "_rels/.rels")
        and not p.lower().endswith(".rels")
        and not p.lower().startswith("_xmlsignatures/")
    ]
    rel_parts = [
        p
        for p in order
        if (p.lower() == "_rels/.rels" or p.lower().endswith(".rels"))
        and not p.lower().startswith("_xmlsignatures/")
    ]

    ET.register_namespace("", _NS_DSIG)
    ET.register_namespace("mdssi", _NS_MDSSI)
    signed_info = ET.Element(f"{{{_NS_DSIG}}}SignedInfo")
    cm = ET.SubElement(signed_info, f"{{{_NS_DSIG}}}CanonicalizationMethod")
    cm.set("Algorithm", _ALG_C14N)
    sm = ET.SubElement(signed_info, f"{{{_NS_DSIG}}}SignatureMethod")
    sm.set("Algorithm", sig_alg_uri)

    sig_time = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    obj_pkg = ET.Element(f"{{{_NS_DSIG}}}Object")
    obj_pkg.set("Id", "idPackageObject")

    # Per ECMA-376 Part 2 §13.2.4.16 / Office 16.0, package part <Reference> entries live
    # inside <Object Id="idPackageObject"><Manifest>; legacy non-Office callers keep them
    # directly inside <SignedInfo>.
    ref_container = (
        ET.SubElement(obj_pkg, f"{{{_NS_DSIG}}}Manifest") if office_compatible else signed_info
    )

    # 1. Relationship parts with RelationshipTransform (excluding signature origin/parts!)
    signed_rels_count = 0
    if office_compatible:
        for rpart in rel_parts:
            try:
                rroot = ET.fromstring(entries[rpart])
            except Exception:
                continue
            kept_rids: list[str] = []
            for rel_el in rroot:
                if rel_el.tag.split("}")[-1] != "Relationship":
                    continue
                rtype = rel_el.attrib.get("Type", "")
                if rtype in (_REL_DSIG_ORIGIN, _REL_DSIG_SIG):
                    continue
                rid = rel_el.attrib.get("Id", "")
                if rid:
                    kept_rids.append(rid)
            if not kept_rids:
                continue

            ct = _content_type_for_part(rpart, defaults, overrides)
            uri = f"/{rpart.lstrip('/')}?ContentType={ct}"
            ref = ET.SubElement(ref_container, f"{{{_NS_DSIG}}}Reference")
            ref.set("URI", uri)
            transforms_el = ET.SubElement(ref, f"{{{_NS_DSIG}}}Transforms")
            tr1 = ET.SubElement(transforms_el, f"{{{_NS_DSIG}}}Transform")
            tr1.set("Algorithm", _ALG_REL_TRANSFORM)
            for sid in sorted(kept_rids):
                rref = ET.SubElement(tr1, f"{{{_NS_MDSSI}}}RelationshipReference")
                rref.set("SourceId", sid)
            tr2 = ET.SubElement(transforms_el, f"{{{_NS_DSIG}}}Transform")
            tr2.set("Algorithm", _ALG_C14N)

            transformed_bytes = _apply_reference_transforms(
                entries[rpart], [tr1, tr2]
            )
            dm = ET.SubElement(ref, f"{{{_NS_DSIG}}}DigestMethod")
            dm.set("Algorithm", digest_uri)
            dv = ET.SubElement(ref, f"{{{_NS_DSIG}}}DigestValue")
            dv.text = base64.b64encode(hashlib_fn(transformed_bytes).digest()).decode("ascii")
            signed_rels_count += 1

    # 2. Content XML/binary package parts
    for part in content_parts:
        ct = _content_type_for_part(part, defaults, overrides)
        uri = f"/{part.lstrip('/')}?ContentType={ct}"
        digest_b64 = base64.b64encode(hashlib_fn(entries[part]).digest()).decode("ascii")
        ref = ET.SubElement(ref_container, f"{{{_NS_DSIG}}}Reference")
        ref.set("URI", uri)
        dm = ET.SubElement(ref, f"{{{_NS_DSIG}}}DigestMethod")
        dm.set("Algorithm", digest_uri)
        dv = ET.SubElement(ref, f"{{{_NS_DSIG}}}DigestValue")
        dv.text = digest_b64

    sp = ET.SubElement(obj_pkg, f"{{{_NS_DSIG}}}SignatureProperties")
    prop = ET.SubElement(sp, f"{{{_NS_DSIG}}}SignatureProperty")
    prop.set("Id", "idSignatureTime")
    prop.set("Target", "#idPackageSignature")
    st_el = ET.SubElement(prop, "SignatureTime", xmlns=_NS_MDSSI)
    fmt_el = ET.SubElement(st_el, "Format")
    fmt_el.text = "YYYY-MM-DDThh:mm:ssZ"
    val_el = ET.SubElement(st_el, "Value")
    val_el.text = sig_time

    # 3. Office SignatureInfoV1 Object ([MS-OFFCRYPTO] §2.5.2.6 full XSD child order)
    extra_objects: list[ET.Element] = [obj_pkg]
    if office_compatible:
        obj_office = ET.Element(f"{{{_NS_DSIG}}}Object")
        obj_office.set("Id", "idOfficeObject")
        sp_off = ET.SubElement(obj_office, f"{{{_NS_DSIG}}}SignatureProperties")
        prop_off = ET.SubElement(sp_off, f"{{{_NS_DSIG}}}SignatureProperty")
        prop_off.set("Id", "idOfficeV1Details")
        prop_off.set("Target", "#idPackageSignature")
        sinfo = ET.SubElement(prop_off, "SignatureInfoV1", xmlns=_NS_OFFICE_DIGSIG)
        for tag_name, val_txt in (
            ("SetupID", None),
            ("SignatureText", None),
            ("SignatureImage", None),
            ("SignatureComments", None),
            ("WindowsVersion", "10.0"),
            ("OfficeVersion", "16.0"),
            ("ApplicationVersion", "16.0"),
            ("Monitors", "1"),
            ("HorizontalResolution", "1920"),
            ("VerticalResolution", "1080"),
            ("ColorDepth", "32"),
            ("SignatureProviderId", "{00000000-0000-0000-0000-000000000000}"),
            ("SignatureProviderUrl", None),
            ("SignatureProviderDetails", "9"),
            ("SignatureType", "1"),
        ):
            child = ET.SubElement(sinfo, tag_name)
            if val_txt is not None:
                child.text = val_txt
        extra_objects.append(obj_office)

    # Assemble complete skeleton <Signature> (including all <Object>s) FIRST so any
    # namespace declarations hoisted onto <Signature> by ElementTree are inherited
    # identically when computing both <Object> digests and <SignedInfo> canonicalization.
    obj_ref_map: dict[str, ET.Element] = {}
    for ob in extra_objects:
        obj_ref = ET.SubElement(signed_info, f"{{{_NS_DSIG}}}Reference")
        obj_ref.set("Type", "http://www.w3.org/2000/09/xmldsig#Object")
        obj_ref.set("URI", f"#{ob.attrib['Id']}")
        obj_dm = ET.SubElement(obj_ref, f"{{{_NS_DSIG}}}DigestMethod")
        obj_dm.set("Algorithm", digest_uri)
        obj_dv = ET.SubElement(obj_ref, f"{{{_NS_DSIG}}}DigestValue")
        obj_dv.text = "PLACEHOLDER"
        obj_ref_map[ob.attrib["Id"]] = obj_dv

    sig_root = ET.Element(f"{{{_NS_DSIG}}}Signature")
    sig_root.set("Id", "idPackageSignature")
    sig_root.append(signed_info)
    sv = ET.SubElement(sig_root, f"{{{_NS_DSIG}}}SignatureValue")
    sv.text = "PLACEHOLDER"
    ki = ET.SubElement(sig_root, f"{{{_NS_DSIG}}}KeyInfo")
    x509_data = ET.SubElement(ki, f"{{{_NS_DSIG}}}X509Data")
    all_certs_der = [leaf_der] + [c for c in chain_ders if c != leaf_der]
    for c_der in all_certs_der:
        x509_cert = ET.SubElement(x509_data, f"{{{_NS_DSIG}}}X509Certificate")
        x509_cert.text = base64.b64encode(c_der).decode("ascii")
    for ob in extra_objects:
        sig_root.append(ob)

    # First pass DOM: compute canonical digest for each #id... <Object> with full ancestor ns
    first_dom = minidom.parseString(ET.tostring(sig_root, encoding="utf-8"))
    for obj_id, dv_el in obj_ref_map.items():
        ob_dom = _find_dom_element_by_id(first_dom, obj_id)
        if ob_dom is None:
            raise ValueError(f"Internal error: Object #{obj_id} missing from signature DOM")
        ob_c14n = _c14n_from_dom(ob_dom, _ALG_C14N)
        dv_el.text = base64.b64encode(hashlib_fn(ob_c14n).digest()).decode("ascii")

    # Second pass DOM: canonicalize final SignedInfo (now containing real Object digests)
    pre_dom = minidom.parseString(ET.tostring(sig_root, encoding="utf-8"))
    si_dom_nodes = [
        n
        for n in pre_dom.documentElement.childNodes
        if n.nodeType == n.ELEMENT_NODE and n.tagName.split(":", 1)[-1] == "SignedInfo"
    ]
    si_c14n = _c14n_from_dom(si_dom_nodes[0], _ALG_C14N)

    # Sign canonicalized SignedInfo bytes
    sig_hash_upper = hash_name.upper()
    if signer_fn is not None:
        sig_raw = signer_fn(si_c14n, sig_hash_upper)
    elif store_thumbprint is not None:
        si_digest = hashlib_fn(si_c14n).digest()
        sig_raw, _win_alg, leaf_der, win_chain = sign_digest_with_store_cert(
            store_thumbprint,
            si_digest,
            hash_alg=sig_hash_upper,
            store_name=store_name,
            store_location=store_location,
            pfx_bytes=pfx_bytes,
            pfx_password=pfx_password.decode("utf-8") if isinstance(pfx_password, bytes) else pfx_password,
        )
        # Update KeyInfo certificates if Windows Store provided chain certificates
        updated_certs = [leaf_der] + [c for c in chain_ders + win_chain if c != leaf_der]
        if len(updated_certs) != len(all_certs_der) or updated_certs != all_certs_der:
            all_certs_der = list(dict.fromkeys(updated_certs))
            for child_el in list(x509_data):
                x509_data.remove(child_el)
            for c_der in all_certs_der:
                x509_cert = ET.SubElement(x509_data, f"{{{_NS_DSIG}}}X509Certificate")
                x509_cert.text = base64.b64encode(c_der).decode("ascii")
    else:
        crypt_hash = {"sha256": hashes.SHA256(), "sha384": hashes.SHA384(), "sha512": hashes.SHA512(), "sha1": hashes.SHA1()}[hash_name]
        if isinstance(private_key, rsa.RSAPublicKey):
            raise TypeError("Expected private key")
        if isinstance(private_key, rsa.RSAPrivateKey):
            sig_raw = private_key.sign(si_c14n, padding.PKCS1v15(), crypt_hash)
        elif isinstance(private_key, ec.EllipticCurvePrivateKey):
            der_sig = private_key.sign(si_c14n, ec.ECDSA(crypt_hash))
            sig_raw = _ecdsa_der_to_raw(der_sig, private_key.curve.key_size)
        else:
            raise TypeError(f"Unsupported private key type for XMLDSig: {type(private_key).__name__}")

    sv.text = base64.b64encode(sig_raw).decode("ascii")

    sig_xml_bytes = b'<?xml version="1.0" encoding="UTF-8"?>' + ET.tostring(
        sig_root, encoding="utf-8"
    )
    origin_rels = _update_origin_rels(existing_origin_rels, sig_filename, append=append)

    all_sig_parts = list(dict.fromkeys(existing_sig_parts + [sig_part_path]))
    entries["_rels/.rels"] = _update_root_rels_for_signatures(entries["_rels/.rels"])
    entries["[Content_Types].xml"] = _update_content_types_for_signatures(
        entries["[Content_Types].xml"],
        all_sig_parts,
        preserve_existing=append,
    )
    entries["_xmlsignatures/origin.sigs"] = entries.get("_xmlsignatures/origin.sigs", b"")
    entries["_xmlsignatures/_rels/origin.sigs.rels"] = origin_rels
    entries[sig_part_path] = sig_xml_bytes

    out_buf = io.BytesIO()
    lower_order = {o.lower(): o for o in order}
    with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name in order:
            zout.writestr(name, entries[name])
        for extra in (
            "_xmlsignatures/origin.sigs",
            "_xmlsignatures/_rels/origin.sigs.rels",
            sig_part_path,
        ):
            if extra.lower() not in lower_order:
                zout.writestr(extra, entries[extra])

    info_summary = {
        "part": sig_part_path,
        "subject": cert_obj.subject.rfc4514_string(),
        "issuer": cert_obj.issuer.rfc4514_string(),
        "signed_at_utc": sig_time,
        "signed_parts_count": len(content_parts) + signed_rels_count,
        "signature_algorithm": sig_alg_uri,
        "cert_count": len(all_certs_der),
    }
    return out_buf.getvalue(), info_summary


def verify_xlsx_bytes(
    xlsx_bytes: bytes,
    *,
    trusted_roots_der: Sequence[bytes] = (),
) -> list[dict[str, Any]]:
    """Verify every XML Signature part under ``_xmlsignatures/`` inside an ``.xlsx``/``.xlsm``."""
    results: list[dict[str, Any]] = []
    with zipfile.ZipFile(io.BytesIO(xlsx_bytes), "r") as zf:
        by_lower: dict[str, bytes] = {
            name.replace("\\", "/").lstrip("/").lower(): zf.read(name)
            for name in zf.namelist()
        }

    sig_parts = sorted(
        k
        for k in by_lower
        if k.startswith("_xmlsignatures/") and k.endswith(".xml") and "/_rels/" not in k
    )
    for sp in sig_parts:
        raw_xml = by_lower[sp]
        record: dict[str, Any] = {
            "part": sp,
            "valid": False,
            "status": "invalid_signature",
            "subject": "",
            "issuer": "",
            "valid_from": "",
            "valid_to": "",
            "signed_parts_count": 0,
            "mismatched_parts": [],
            "chain_trusted": False,
            "chain_status": "UNKNOWN",
            "signature_algorithm": "",
            "cert_count": 0,
            "error": "",
        }
        try:
            root = ET.fromstring(raw_xml)
            si = root.find(f"{{{_NS_DSIG}}}SignedInfo")
            sv = root.find(f"{{{_NS_DSIG}}}SignatureValue")
            cert_els = root.findall(f".//{{{_NS_DSIG}}}X509Certificate")
            valid_cert_els = [el for el in cert_els if el.text and el.text.strip()]
            if si is None or sv is None or not valid_cert_els or not sv.text:
                record["error"] = "Missing SignedInfo, SignatureValue, or X509Certificate"
                results.append(record)
                continue

            certs_der = [base64.b64decode("".join(el.text.split())) for el in valid_cert_els]
            loaded_certs = [x509.load_der_x509_certificate(d) for d in certs_der]
            # Pick the end-entity signing leaf cert: skip CA certs and certs that issued
            # a *different* cert in the bundle, while keeping self-signed leaf certs intact.
            other_issuers: set[str] = set()
            for i, c1 in enumerate(loaded_certs):
                subj1 = c1.subject.rfc4514_string()
                for j, c2 in enumerate(loaded_certs):
                    if i != j and c2.issuer.rfc4514_string() == subj1:
                        other_issuers.add(subj1)
                        break
            leaf_idx = 0
            for idx, c_obj in enumerate(loaded_certs):
                is_ca = False
                try:
                    is_ca = bool(
                        c_obj.extensions.get_extension_for_class(x509.BasicConstraints).value.ca
                    )
                except x509.ExtensionNotFound:
                    pass
                subj = c_obj.subject.rfc4514_string()
                if (subj not in other_issuers and not is_ca) or len(loaded_certs) == 1:
                    leaf_idx = idx
                    break
            cert_der = certs_der[leaf_idx]
            extra_certs_der = [d for idx, d in enumerate(certs_der) if idx != leaf_idx]
            cert = loaded_certs[leaf_idx]
            record["subject"] = cert.subject.rfc4514_string()
            record["issuer"] = cert.issuer.rfc4514_string()
            record["valid_from"] = cert.not_valid_before_utc.isoformat()
            record["valid_to"] = cert.not_valid_after_utc.isoformat()
            record["cert_count"] = len(certs_der)

            chain_info = verify_cert_chain_windows(
                cert_der,
                extra_certs_der,
                trusted_roots_der=trusted_roots_der,
            )
            record["chain_trusted"] = bool(chain_info["trusted"])
            record["chain_status"] = str(chain_info["status"])

            dom = minidom.parseString(raw_xml.decode("utf-8-sig").encode("utf-8"))
            si_dom_nodes = [
                n
                for n in dom.documentElement.childNodes
                if n.nodeType == n.ELEMENT_NODE and n.tagName.split(":", 1)[-1] == "SignedInfo"
            ]
            if not si_dom_nodes:
                record["error"] = "SignedInfo DOM node not found"
                results.append(record)
                continue
            cm_el = si.find(f"{{{_NS_DSIG}}}CanonicalizationMethod")
            cm_alg = cm_el.attrib.get("Algorithm", _ALG_C14N) if cm_el is not None else _ALG_C14N
            if cm_alg not in (_ALG_C14N, _ALG_C14N_COMMENTS, _ALG_EXC_C14N, _ALG_EXC_C14N_COMMENTS):
                record["status"] = "unsupported_algorithm"
                record["error"] = f"Unsupported CanonicalizationMethod: {cm_alg!r}"
                results.append(record)
                continue

            si_c14n = _c14n_from_dom(si_dom_nodes[0], cm_alg, cm_el)
            sig_bytes = base64.b64decode("".join(sv.text.split()))
            pub_key = cert.public_key()
            sm_el = si.find(f"{{{_NS_DSIG}}}SignatureMethod")
            sm_alg = sm_el.attrib.get("Algorithm", "") if sm_el is not None else ""
            record["signature_algorithm"] = sm_alg

            alg_spec = _SIGNATURE_ALGS.get(sm_alg)
            if alg_spec is None:
                record["status"] = "unsupported_algorithm"
                record["error"] = f"Unsupported SignatureMethod algorithm: {sm_alg!r}"
                results.append(record)
                continue
            expected_key_kind, hash_cls, _hash_upper = alg_spec
            hash_alg: hashes.HashAlgorithm = hash_cls()

            if expected_key_kind == "RSA" and isinstance(pub_key, rsa.RSAPublicKey):
                pub_key.verify(sig_bytes, si_c14n, padding.PKCS1v15(), hash_alg)
            elif expected_key_kind == "ECDSA" and isinstance(pub_key, ec.EllipticCurvePublicKey):
                der_sig = _ecdsa_raw_to_der(sig_bytes, pub_key.curve.key_size)
                pub_key.verify(der_sig, si_c14n, ec.ECDSA(hash_alg))
            else:
                raise TypeError(
                    f"Key/SignatureMethod mismatch: key={type(pub_key).__name__}, alg={sm_alg}"
                )

            mismatches: list[str] = []
            unsupported_digest: str | None = None
            unsupported_transform: str | None = None
            part_refs = 0
            signed_object_ids: set[str] = set()

            def _verify_ref_list(refs: list[ET.Element], *, inside_manifest: bool = False) -> None:
                nonlocal unsupported_digest, unsupported_transform, part_refs
                for ref in refs:
                    uri = ref.attrib.get("URI", "")
                    dm_el = ref.find(f"{{{_NS_DSIG}}}DigestMethod")
                    dv_el = ref.find(f"{{{_NS_DSIG}}}DigestValue")
                    if dm_el is None or dv_el is None or not dv_el.text:
                        mismatches.append(uri)
                        continue
                    dm_alg = dm_el.attrib.get("Algorithm", "")
                    digest_fn = _DIGEST_HASH_MODS.get(dm_alg)
                    if digest_fn is None:
                        unsupported_digest = dm_alg
                        break
                    hasher = digest_fn()
                    expected_b64 = "".join(dv_el.text.split())

                    transforms_container = ref.find(f"{{{_NS_DSIG}}}Transforms")
                    transforms = (
                        list(transforms_container.findall(f"{{{_NS_DSIG}}}Transform"))
                        if transforms_container is not None
                        else []
                    )

                    if uri.startswith("#"):
                        target_id = uri[1:]
                        target_dom = _find_dom_element_by_id(dom, target_id)
                        if target_dom is None:
                            mismatches.append(uri)
                            continue
                        if not inside_manifest:
                            signed_object_ids.add(target_id)
                        c14n_alg = _ALG_C14N
                        c14n_tr: ET.Element | None = None
                        if transforms:
                            last_tr = transforms[-1]
                            c14n_alg = last_tr.attrib.get("Algorithm", _ALG_C14N)
                            c14n_tr = last_tr
                        if c14n_alg not in (
                            _ALG_C14N,
                            _ALG_C14N_COMMENTS,
                            _ALG_EXC_C14N,
                            _ALG_EXC_C14N_COMMENTS,
                        ):
                            unsupported_transform = c14n_alg
                            break
                        c14n_obj = _c14n_from_dom(target_dom, c14n_alg, c14n_tr)
                        hasher.update(c14n_obj)
                    else:
                        part_refs += 1
                        zip_key = uri.split("?", 1)[0].lstrip("/").lower()
                        part_bytes = by_lower.get(zip_key)
                        if part_bytes is None:
                            mismatches.append(uri)
                            continue
                        if transforms:
                            try:
                                part_bytes = _apply_reference_transforms(part_bytes, transforms)
                            except ValueError as tr_exc:
                                unsupported_transform = str(tr_exc)
                                break
                        hasher.update(part_bytes)

                    actual_b64 = base64.b64encode(hasher.digest()).decode("ascii")
                    if actual_b64 != expected_b64:
                        mismatches.append(uri)

            _verify_ref_list(list(si.findall(f"{{{_NS_DSIG}}}Reference")))

            # ECMA-376 Part 2 §13.2.4.16: package part References live inside <Object><Manifest>
            # (or directly in a referenced <Manifest Id="..."> element).
            if unsupported_digest is None and unsupported_transform is None:
                manifest_refs: list[ET.Element] = []
                for man_el in root.findall(f".//{{{_NS_DSIG}}}Manifest"):
                    man_id = man_el.attrib.get("Id")
                    parent_obj_id = None
                    for obj_el in root.findall(f"{{{_NS_DSIG}}}Object"):
                        if man_el in list(obj_el.iter()):
                            parent_obj_id = obj_el.attrib.get("Id")
                            break
                    if (man_id and man_id in signed_object_ids) or (
                        parent_obj_id and parent_obj_id in signed_object_ids
                    ):
                        manifest_refs.extend(man_el.findall(f"{{{_NS_DSIG}}}Reference"))
                if manifest_refs:
                    _verify_ref_list(manifest_refs, inside_manifest=True)

            if unsupported_digest is not None:
                record["status"] = "unsupported_algorithm"
                record["error"] = f"Unsupported DigestMethod algorithm: {unsupported_digest!r}"
                results.append(record)
                continue
            if unsupported_transform is not None:
                record["status"] = "unsupported_algorithm"
                record["error"] = f"Unsupported Reference Transform: {unsupported_transform}"
                results.append(record)
                continue

            record["signed_parts_count"] = part_refs
            record["mismatched_parts"] = mismatches
            if mismatches:
                record["status"] = "tampered"
                record["error"] = f"Digest mismatch on {len(mismatches)} signed reference(s)"
            else:
                record["valid"] = True
                record["status"] = "valid"
        except Exception as exc:
            record["status"] = "invalid_signature"
            record["error"] = str(exc)
        results.append(record)
    return results
