"""Phase 11B tests: Enterprise XMLDSig (CA/PKCS#12/WinStore), Co-Authoring Sync/TLS, Ink Smoothing & Ink-to-Shape."""

from __future__ import annotations

import base64
import datetime
import hashlib
import io
import json
import math
import os
from pathlib import Path
import subprocess
import sys
from typing import Any
import zipfile
from xml.dom import minidom
import xml.etree.ElementTree as ET

from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import ec, padding, rsa
from cryptography.hazmat.primitives.serialization import pkcs12
from cryptography.x509.oid import NameOID
from PySide6.QtCore import QPointF
from PySide6.QtGui import QPainterPath
from PySide6.QtWidgets import QMenu

REPO_ROOT = Path(__file__).resolve().parents[2]


def _make_ca_and_leaf_certs() -> dict[str, Any]:
    now = datetime.datetime.now(datetime.timezone.utc)
    ca_key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    ca_name = x509.Name(
        [
            x509.NameAttribute(NameOID.COMMON_NAME, "HMS Enterprise Root CA"),
            x509.NameAttribute(NameOID.ORGANIZATION_NAME, "HMS Engineering"),
        ]
    )
    ca_cert = (
        x509.CertificateBuilder()
        .subject_name(ca_name)
        .issuer_name(ca_name)
        .public_key(ca_key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - datetime.timedelta(days=2))
        .not_valid_after(now + datetime.timedelta(days=3650))
        .add_extension(x509.BasicConstraints(ca=True, path_length=None), critical=True)
        .add_extension(
            x509.KeyUsage(
                digital_signature=False,
                content_commitment=False,
                key_encipherment=False,
                data_encipherment=False,
                key_agreement=False,
                key_cert_sign=True,
                crl_sign=True,
                encipher_only=False,
                decipher_only=False,
            ),
            critical=True,
        )
        .sign(ca_key, hashes.SHA256())
    )

    inter_key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    inter_name = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "HMS Issuing CA")])
    inter_cert = (
        x509.CertificateBuilder()
        .subject_name(inter_name)
        .issuer_name(ca_name)
        .public_key(inter_key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - datetime.timedelta(days=1))
        .not_valid_after(now + datetime.timedelta(days=1800))
        .add_extension(x509.BasicConstraints(ca=True, path_length=0), critical=True)
        .add_extension(
            x509.KeyUsage(
                digital_signature=False,
                content_commitment=False,
                key_encipherment=False,
                data_encipherment=False,
                key_agreement=False,
                key_cert_sign=True,
                crl_sign=True,
                encipher_only=False,
                decipher_only=False,
            ),
            critical=True,
        )
        .sign(ca_key, hashes.SHA256())
    )

    ec_key = ec.generate_private_key(ec.SECP256R1())
    ec_cert = (
        x509.CertificateBuilder()
        .subject_name(x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "Alice ECDSA Signer")]))
        .issuer_name(inter_name)
        .public_key(ec_key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - datetime.timedelta(days=1))
        .not_valid_after(now + datetime.timedelta(days=90))
        .add_extension(x509.BasicConstraints(ca=False, path_length=None), critical=True)
        .sign(inter_key, hashes.SHA256())
    )
    ec_pfx = pkcs12.serialize_key_and_certificates(
        b"alice-ec",
        ec_key,
        ec_cert,
        [inter_cert, ca_cert],
        serialization.BestAvailableEncryption(b"p12secret"),
    )

    rsa_key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    rsa_cert = (
        x509.CertificateBuilder()
        .subject_name(x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "Bob CNG WinStore")]))
        .issuer_name(ca_name)
        .public_key(rsa_key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - datetime.timedelta(days=1))
        .not_valid_after(now + datetime.timedelta(days=90))
        .add_extension(x509.BasicConstraints(ca=False, path_length=None), critical=True)
        .sign(ca_key, hashes.SHA256())
    )
    rsa_pfx = pkcs12.serialize_key_and_certificates(
        b"bob-rsa",
        rsa_key,
        rsa_cert,
        [ca_cert],
        serialization.BestAvailableEncryption(b"winsecret"),
    )

    exp_key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    exp_cert = (
        x509.CertificateBuilder()
        .subject_name(x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "Expired Carol")]))
        .issuer_name(ca_name)
        .public_key(exp_key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - datetime.timedelta(days=30))
        .not_valid_after(now - datetime.timedelta(days=1))
        .add_extension(x509.BasicConstraints(ca=False, path_length=None), critical=True)
        .sign(ca_key, hashes.SHA256())
    )

    return {
        "ca_der": ca_cert.public_bytes(serialization.Encoding.DER),
        "ec_pfx": ec_pfx,
        "rsa_pfx": rsa_pfx,
        "expired_der": exp_cert.public_bytes(serialization.Encoding.DER),
    }


def test_xmldsig_pkcs12_ecdsa_ephemeral_winstore_cosign_and_trust_chain(
    qtbot, tmp_path: Path, monkeypatch
) -> None:
    from hms_excel.app import ExcelMainWindow
    from hms_excel.security import (
        list_store_certificates,
        load_pkcs12_credentials,
        sign_xlsx_bytes,
        verify_cert_chain_windows,
        verify_xlsx_bytes,
    )

    pki = _make_ca_and_leaf_certs()
    ec_pfx_file = tmp_path / "alice_ec.p12"
    ec_pfx_file.write_bytes(pki["ec_pfx"])

    _k, loaded_cert, chain = load_pkcs12_credentials(ec_pfx_file, "p12secret")
    assert "Alice ECDSA Signer" in loaded_cert.subject.rfc4514_string()
    assert len(chain) == 2

    win = ExcelMainWindow()
    qtbot.addWidget(win)
    win.bridge.set_cell_input(0, 0, "Contract Total")
    win.bridge.set_cell_input(0, 1, "99500")
    xlsx_path = tmp_path / "enterprise_signed.xlsx"
    win.bridge.save_file(xlsx_path)

    # 1. Sign via ECDSA PKCS#12 + Office RelationshipTransform & #idOfficeObject
    s1_bytes, sum1 = sign_xlsx_bytes(
        xlsx_path.read_bytes(),
        pfx_path=ec_pfx_file,
        pfx_password="p12secret",
    )
    assert sum1["signature_algorithm"].endswith("#ecdsa-sha256")
    assert sum1["cert_count"] >= 2

    with zipfile.ZipFile(io.BytesIO(s1_bytes), "r") as zf:
        sig1_text = zf.read("_xmlsignatures/sig1.xml").decode("utf-8")
        assert "RelationshipTransform" in sig1_text
        assert "#idOfficeObject" in sig1_text
        assert "SignatureInfoV1" in sig1_text
        assert "<Manifest>" in sig1_text

    # Tampering worksheet XML under OPC <Manifest> MUST be detected
    tamper_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(s1_bytes), "r") as zin:
        with zipfile.ZipFile(tamper_buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                payload = zin.read(item.filename)
                if item.filename.lower() == "xl/workbook.xml":
                    payload = payload.replace(b"Sheet1", b"SheetZ")
                zout.writestr(item.filename, payload)
    tampered_opc = verify_xlsx_bytes(tamper_buf.getvalue())
    assert len(tampered_opc) == 1
    assert tampered_opc[0]["valid"] is False
    assert tampered_opc[0]["status"] == "tampered"
    assert any("workbook.xml" in m.lower() for m in tampered_opc[0]["mismatched_parts"])

    # Self-signed leaf + unrelated user cert inside same PFX must still verify leaf cleanly
    unrelated_k = rsa.generate_private_key(65537, 2048)
    now_u = datetime.datetime.now(datetime.timezone.utc)
    unrelated_cert = (
        x509.CertificateBuilder()
        .subject_name(x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "OtherUserLeaf")]))
        .issuer_name(x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "OtherUserLeaf")]))
        .public_key(unrelated_k.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now_u - datetime.timedelta(minutes=5))
        .not_valid_after(now_u + datetime.timedelta(days=10))
        .sign(unrelated_k, hashes.SHA256())
    )
    ss_k = rsa.generate_private_key(65537, 2048)
    ss_cert = (
        x509.CertificateBuilder()
        .subject_name(x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "SelfSignedMain")]))
        .issuer_name(x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "SelfSignedMain")]))
        .public_key(ss_k.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now_u - datetime.timedelta(minutes=5))
        .not_valid_after(now_u + datetime.timedelta(days=10))
        .sign(ss_k, hashes.SHA256())
    )
    ss_bytes, _ = sign_xlsx_bytes(
        xlsx_path.read_bytes(),
        cert_der=ss_cert.public_bytes(serialization.Encoding.DER),
        key_pem=ss_k.private_bytes(
            serialization.Encoding.PEM,
            serialization.PrivateFormat.PKCS8,
            serialization.NoEncryption(),
        ),
        extra_certs_der=[unrelated_cert.public_bytes(serialization.Encoding.DER)],
    )
    ss_res = verify_xlsx_bytes(ss_bytes)
    assert len(ss_res) == 1
    assert ss_res[0]["valid"] is True
    assert "SelfSignedMain" in ss_res[0]["subject"]
    assert ss_res[0]["chain_status"] == "SELF_SIGNED"

    # 2. Co-sign (sig2.xml) using ephemeral Windows PFX store + NCryptSignHash
    ephemeral_certs = list_store_certificates(
        pfx_bytes=pki["rsa_pfx"],
        pfx_password="winsecret",
        require_private_key=True,
    )
    assert len(ephemeral_certs) >= 1
    rsa_info = next(c for c in ephemeral_certs if "Bob CNG WinStore" in c.subject)
    assert rsa_info.key_algorithm == "RSA" and rsa_info.has_private_key is True

    s2_bytes, sum2 = sign_xlsx_bytes(
        s1_bytes,
        pfx_bytes=pki["rsa_pfx"],
        pfx_password="winsecret",
        store_thumbprint=rsa_info.thumbprint_sha1,
        append=True,
    )
    assert sum2["part"] == "_xmlsignatures/sig2.xml"

    # Without custom trusted root -> mathematically valid, chain untrusted
    untrusted_res = verify_xlsx_bytes(s2_bytes)
    assert len(untrusted_res) == 2
    assert all(r["valid"] is True and r["status"] == "valid" for r in untrusted_res)
    assert all(r["chain_trusted"] is False for r in untrusted_res)

    # With CA root pinned into isolated HCERTCHAINENGINE -> both TRUSTED_CA
    trusted_res = verify_xlsx_bytes(s2_bytes, trusted_roots_der=[pki["ca_der"]])
    assert len(trusted_res) == 2
    assert all(
        r["valid"] is True
        and r["chain_trusted"] is True
        and r["chain_status"] == "TRUSTED_CA"
        for r in trusted_res
    )

    # Expired cert check via Windows CertGetCertificateChain
    exp_check = verify_cert_chain_windows(
        pki["expired_der"], trusted_roots_der=[pki["ca_der"]]
    )
    assert exp_check["trusted"] is False
    assert exp_check["status"] == "EXPIRED"

    # 3. Verify Office Exclusive C14N + InclusiveNamespaces + RelationshipTransform unordered rels
    exc_buf = io.BytesIO()
    sample_key = rsa.generate_private_key(65537, 2048)
    now = datetime.datetime.now(datetime.timezone.utc)
    sample_cert = (
        x509.CertificateBuilder()
        .subject_name(x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "ExcC14N Office")]))
        .issuer_name(x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "ExcC14N Office")]))
        .public_key(sample_key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - datetime.timedelta(minutes=5))
        .not_valid_after(now + datetime.timedelta(days=30))
        .sign(sample_key, hashes.SHA256())
    )
    rels_raw = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin" Target="_xmlsignatures/origin.sigs"/>'
        b'<Relationship Id="rId2" Type="http://example.com/b" Target="b.xml"/>'
        b'<Relationship Id="rId1" Type="http://example.com/a" Target="a.xml"/>'
        b"</Relationships>"
    )
    rels_c14n = (
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Target="a.xml" TargetMode="Internal" Type="http://example.com/a"></Relationship>'
        b'<Relationship Id="rId2" Target="b.xml" TargetMode="Internal" Type="http://example.com/b"></Relationship>'
        b"</Relationships>"
    )
    rels_dig = base64.b64encode(hashlib.sha256(rels_c14n).digest()).decode("ascii")
    custom_sig_template = f"""<?xml version="1.0" encoding="UTF-8"?>
<Signature xmlns="http://www.w3.org/2000/09/xmldsig#" xmlns:unused="http://unused.example" xmlns:custom="http://custom.example" Id="idPackageSignature">
  <SignedInfo>
    <CanonicalizationMethod Algorithm="http://www.w3.org/2001/10/xml-exc-c14n#">
      <InclusiveNamespaces xmlns="http://www.w3.org/2001/10/xml-exc-c14n#" PrefixList="custom"/>
    </CanonicalizationMethod>
    <SignatureMethod Algorithm="http://www.w3.org/2001/04/xmldsig-more#rsa-sha256"/>
    <Reference URI="/_rels/.rels?ContentType=application/vnd.openxmlformats-package.relationships+xml">
      <Transforms>
        <Transform Algorithm="http://schemas.openxmlformats.org/package/2006/RelationshipTransform">
          <mdssi:RelationshipReference xmlns:mdssi="http://schemas.openxmlformats.org/package/2006/digital-signature" SourceId="rId1"/>
          <mdssi:RelationshipReference xmlns:mdssi="http://schemas.openxmlformats.org/package/2006/digital-signature" SourceId="rId2"/>
        </Transform>
        <Transform Algorithm="http://www.w3.org/2001/10/xml-exc-c14n#"/>
      </Transforms>
      <DigestMethod Algorithm="http://www.w3.org/2001/04/xmlenc#sha256"/>
      <DigestValue>{rels_dig}</DigestValue>
    </Reference>
  </SignedInfo>
  <SignatureValue>SIGPLACEHOLDER</SignatureValue>
  <KeyInfo><X509Data><X509Certificate>{base64.b64encode(sample_cert.public_bytes(serialization.Encoding.DER)).decode("ascii")}</X509Certificate></X509Data></KeyInfo>
</Signature>"""
    from hms_excel.security.xmldsig import _c14n_from_dom

    dom = minidom.parseString(custom_sig_template.encode("utf-8"))
    si_node = dom.getElementsByTagName("SignedInfo")[0]
    cm_root = ET.fromstring(custom_sig_template).find(
        ".//{http://www.w3.org/2000/09/xmldsig#}CanonicalizationMethod"
    )
    si_exc_c14n = _c14n_from_dom(si_node, "http://www.w3.org/2001/10/xml-exc-c14n#", cm_root)
    assert b"xmlns:unused" not in si_exc_c14n
    assert b"xmlns:custom" in si_exc_c14n
    sig_val = base64.b64encode(
        sample_key.sign(si_exc_c14n, padding.PKCS1v15(), hashes.SHA256())
    ).decode("ascii")
    final_exc_sig = custom_sig_template.replace("SIGPLACEHOLDER", sig_val).encode("utf-8")
    with zipfile.ZipFile(exc_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        zout.writestr("_rels/.rels", rels_raw)
        zout.writestr("_xmlsignatures/sig1.xml", final_exc_sig)
    exc_res = verify_xlsx_bytes(exc_buf.getvalue())
    assert len(exc_res) == 1
    assert exc_res[0]["valid"] is True and exc_res[0]["status"] == "valid"

    # 4. DigitalSignaturesDialog UI PKCS#12 + Co-sign flow
    ui_xlsx = tmp_path / "ui_signed.xlsx"
    win.bridge.save_file(ui_xlsx)
    win.bridge.open_file(ui_xlsx)
    dlg = win.open_digital_signatures_dialog()
    monkeypatch.setattr("hms_excel.ui.dialogs.review_dialogs.QMessageBox.information", lambda *a, **k: None)
    idx_p12 = dlg.source_combo.findData("pkcs12")
    assert idx_p12 >= 0
    dlg.source_combo.setCurrentIndex(idx_p12)
    dlg.pfx_path_edit.setText(str(ec_pfx_file))
    dlg.pfx_password_edit.setText("p12secret")
    dlg._on_sign()
    assert "Valid (1 signature" in dlg.status_label.text()

    dlg.append_chk.setChecked(True)
    idx_self = dlg.source_combo.findData("self_signed")
    dlg.source_combo.setCurrentIndex(idx_self)
    dlg._on_sign()
    assert "Valid (2 signature" in dlg.status_label.text()
    assert dlg.sigs_list.count() == 2

    # 5. Live EXCEL.EXE 16.0 OPC interoperability check (when installed)
    from tests.oracle import is_excel_com_available
    from tests.oracle.run_differential import excel_app

    if is_excel_com_available():
        import gc

        with excel_app() as excel:
            wb = excel.Workbooks.Open(str(ui_xlsx), ReadOnly=True)
            try:
                sigs = wb.Signatures
                assert sigs.Count >= 1
                sig_item = sigs.Item(1)
                details = sig_item.Details
                assert sig_item.IsSigned is True
                # msoContentVerResValid == 3 in MS Office object model
                assert int(details.ContentVerificationResults) == 3
                del details, sig_item, sigs
            finally:
                wb.Close(False)
                del wb
                gc.collect()


def test_coauthoring_sheet_ops_undo_redo_wss_tls_and_audit_export(
    qtbot, tmp_path: Path, monkeypatch
) -> None:
    from hms_excel.app import ExcelMainWindow

    host_win = ExcelMainWindow()
    guest_win = ExcelMainWindow()
    qtbot.addWidget(host_win)
    qtbot.addWidget(guest_win)

    host_win.bridge.set_cell_input(0, 0, "Initial")
    host_dlg = host_win.open_coauthor_dialog()
    host_dlg.name_edit.setText("AliceHost")
    host_dlg.tls_chk.setChecked(True)
    host_dlg._on_host()
    url = host_win.collab_controller.session_url
    assert url.startswith("wss://127.0.0.1:")

    guest_win.collab_controller.join_session(url, display_name="BobGuest")
    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and guest_win.bridge.get_cell_raw_input(0, 0) == "Initial"
            and len(host_win.collab_controller.remote_peers) == 1
        ),
        timeout=4000,
    )

    # Sheet Add + Cell write
    host_win.bridge.add_sheet("Revenue", switch=True)
    host_win.bridge.set_cell_input(0, 0, "=10+25", sheet="Revenue")
    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and "Revenue" in guest_win.bridge.sheet_names()
            and guest_win.bridge.get_cell_value(0, 0, sheet="Revenue") == 35.0
        ),
        timeout=4000,
    )

    # Sheet Rename
    host_win.bridge.rename_sheet("Revenue", "Forecast")
    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and "Forecast" in guest_win.bridge.sheet_names()
            and "Revenue" not in guest_win.bridge.sheet_names()
            and guest_win.bridge.get_cell_value(0, 0, sheet="Forecast") == 35.0
        ),
        timeout=4000,
    )

    # Sheet Reorder (move Forecast before Sheet1)
    host_win.bridge.move_sheet(0, sheet="Forecast")
    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and list(guest_win.bridge.sheet_names())[0] == "Forecast"
        ),
        timeout=4000,
    )

    # Sheet Add + Delete
    host_win.bridge.add_sheet("TempSheet", switch=False)
    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and "TempSheet" in guest_win.bridge.sheet_names()
        ),
        timeout=4000,
    )
    host_win.bridge.delete_sheet("TempSheet")
    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and "TempSheet" not in guest_win.bridge.sheet_names()
        ),
        timeout=4000,
    )

    # Undo & Redo of add_sheet MUST replicate across wss:// peers (regression check)
    host_win.bridge.add_sheet("UndoSheet", switch=False)
    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and "UndoSheet" in guest_win.bridge.sheet_names()
        ),
        timeout=4000,
    )
    assert host_win.bridge.undo() is True
    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and "UndoSheet" not in guest_win.bridge.sheet_names()
        ),
        timeout=4000,
    )
    assert host_win.bridge.redo() is True
    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and "UndoSheet" in guest_win.bridge.sheet_names()
        ),
        timeout=4000,
    )

    # Undo & Redo cell mutation replication across wss://
    host_win.bridge.set_cell_input(1, 1, "555", sheet="Forecast")
    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and guest_win.bridge.get_cell_value(1, 1, sheet="Forecast") == 555.0
        ),
        timeout=4000,
    )
    assert host_win.bridge.undo() is True
    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and guest_win.bridge.get_cell_raw_input(1, 1, sheet="Forecast") is None
        ),
        timeout=4000,
    )
    assert host_win.bridge.redo() is True
    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and guest_win.bridge.get_cell_value(1, 1, sheet="Forecast") == 555.0
        ),
        timeout=4000,
    )

    # Track Changes Audit Report Export
    host_win.bridge.set_change_tracking_enabled(True, author="AliceHost")
    host_win.bridge.set_cell_input(2, 0, "AuditEntry", sheet="Forecast")
    monkeypatch.setattr("hms_excel.ui.dialogs.collab_pane.QMessageBox.warning", lambda *a, **k: None)
    exported_sheet = host_dlg._on_export_report()
    assert exported_sheet == "Audit_ChangeLog"
    assert "Audit_ChangeLog" in host_win.bridge.sheet_names()
    assert host_win.bridge.get_cell_raw_input(0, 0, sheet="Audit_ChangeLog") == "Kind"
    assert host_win.bridge.get_cell_raw_input(1, 0, sheet="Audit_ChangeLog") == "TrackChange"
    assert host_win.bridge.get_cell_raw_input(1, 4, sheet="Audit_ChangeLog") == "AuditEntry"

    guest_win.collab_controller.disconnect_session()
    host_win.collab_controller.disconnect_session()


def test_ink_bezier_smoothing_color_width_ink_to_shape_and_directwrite(qtbot) -> None:
    from hms_excel.app import ExcelMainWindow
    from hms_excel.ui.grid_canvas import GridCanvas

    # 1. Verify quadratic Bezier midpoint curve smoothing generates CurveToElement segments
    smooth_path = GridCanvas.build_smooth_ink_path(
        [QPointF(10, 10), QPointF(30, 45), QPointF(60, 15), QPointF(90, 40)]
    )
    elem_types = {smooth_path.elementAt(i).type for i in range(smooth_path.elementCount())}
    assert QPainterPath.ElementType.CurveToElement in elem_types

    # 2. Verify ribbon spec NUB token DrawAndHoldInkToShape and split menus
    spec_data = json.loads((REPO_ROOT / "data" / "excel_spec" / "ribbon_commands.json").read_text("utf-8"))
    review_tab = next(
        t for t in spec_data["tabs"] if t.get("id") == "TabReview" or t.get("label") == "Review"
    )
    group_ink = next(g for g in review_tab["groups"] if g["id"] == "GroupInk")
    ink_shape_cmd = next(c for c in group_ink["commands"] if c["id"] == "review.ink_to_shape")
    assert ink_shape_cmd["nub_token"] == "DrawAndHoldInkToShape"

    win = ExcelMainWindow()
    qtbot.addWidget(win)
    pen_menu = QMenu(win)
    win._build_ink_pen_menu(pen_menu)
    blue_act = next(a for a in pen_menu.actions() if "Blue Ink" in a.text())
    blue_act.trigger()
    thick_act = next(a for a in pen_menu.actions() if "Thick" in a.text())
    thick_act.trigger()
    col_rgb, w_px, _op = win.grid_canvas.ink_style("pen")
    assert col_rgb == 0x2563EB and w_px == 4.5

    # 3. Geometric Ink-to-Shape recognition (ellipse, rect, line, rightArrow) & atomic undo
    circle_pts = [
        (100.0 + 40.0 * math.cos(2.0 * math.pi * k / 24), 100.0 + 40.0 * math.sin(2.0 * math.pi * k / 24))
        for k in range(25)
    ]
    rect_pts = [
        (200.0, 80.0), (250.0, 80.0), (300.0, 80.0),
        (300.0, 110.0), (300.0, 140.0),
        (250.0, 140.0), (200.0, 140.0),
        (200.0, 110.0), (202.0, 82.0),
    ]
    line_pts = [(80.0, 220.0), (140.0, 222.0), (200.0, 220.0), (260.0, 221.0)]
    arrow_pts = [
        (320.0, 220.0), (360.0, 220.0), (400.0, 220.0),
        (430.0, 220.0), (410.0, 206.0),
    ]

    for pts in (circle_pts, rect_pts, line_pts, arrow_pts):
        win.bridge.add_ink_stroke(pts, color_rgb=col_rgb, width_px=w_px)
    assert len(win.bridge.list_ink_strokes()) == 4

    win.execute_command("review.ink_to_shape")
    assert win.bridge.list_ink_strokes() == []
    shapes = [d for d in win.bridge.list_drawings() if d.get("kind") == "shape"]
    presets = {d["preset"] for d in shapes}
    assert presets == {"ellipse", "rect", "line", "arrow_right"}

    # Single atomic undo restores all 4 ink strokes and removes the 4 shapes
    assert win.bridge.undo() is True
    assert len(win.bridge.list_ink_strokes()) == 4
    assert [d for d in win.bridge.list_drawings() if d.get("kind") == "shape"] == []

    # 4. Native Windows DirectWrite Review tab width must stay <= 1200px with 3x2 Ink group
    code = (
        "from PySide6.QtWidgets import QApplication\n"
        "from hms_excel.app import ExcelMainWindow\n"
        "app = QApplication([])\n"
        "w = ExcelMainWindow()\n"
        "w.resize(1200, 760)\n"
        "w.show()\n"
        "w.ribbon.ensure_all_tabs_built()\n"
        "w.ribbon.select_tab('Review')\n"
        "app.processEvents()\n"
        "rw = w.ribbon.minimumSizeHint().width()\n"
        "dw = w.ribbon._stack.currentWidget().minimumSizeHint().width()\n"
        "print('REVIEW_DIRECTWRITE', rw, dw)\n"
        "assert rw <= 1200 and dw <= 1200, f'Review overflow: rw={rw}, dw={dw}'\n"
        "w.close()\n"
    )
    env = dict(os.environ)
    env.pop("QT_QPA_PLATFORM", None)
    existing_pp = env.get("PYTHONPATH")
    env["PYTHONPATH"] = (
        f"{REPO_ROOT}{os.pathsep}{existing_pp}" if existing_pp else str(REPO_ROOT)
    )
    proc = subprocess.run(
        [sys.executable, "-c", code],
        cwd=str(REPO_ROOT),
        env=env,
        capture_output=True,
        text=True,
        timeout=30,
    )
    assert proc.returncode == 0, proc.stdout + "\n" + proc.stderr
    assert "REVIEW_DIRECTWRITE" in proc.stdout
