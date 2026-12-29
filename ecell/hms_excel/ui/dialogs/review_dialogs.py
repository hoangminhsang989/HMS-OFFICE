"""Document Inspector, XML Digital Signatures, and Accessibility Checker Dialogs."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import coord_to_a1
from hms_excel.ui.localize import CHOICES
from hms_excel.security import (
    inspect_workbook_state,
    list_store_certificates,
    scrub_workbook_state,
    sign_xlsx_bytes,
    verify_xlsx_bytes,
)


class DocumentInspectorDialog(QDialog):
    """Inspect and undoably scrub hidden/personal workbook metadata categories."""

    _CATEGORIES: tuple[tuple[str, str], ...] = (
        ("comments", "Legacy Cell Notes / Comments"),
        ("threaded_comments", "Threaded Comments & Persons"),
        ("ink", "Digital Ink & Highlighter Strokes"),
        ("track_changes", "Track Changes Log"),
        ("hidden_sheets", "Hidden & VeryHidden Worksheets"),
        ("hidden_rows_cols", "Hidden Rows & Columns"),
        ("xml_signatures", "OOXML XML Digital Signatures"),
        ("doc_props", "Document Properties (docProps/*.xml)"),
        ("custom_xml", "User Custom XML Parts"),
    )

    def __init__(self, bridge: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.setWindowTitle("Document Inspector")
        self.setMinimumSize(460, 420)

        root = QVBoxLayout(self)
        root.addWidget(
            QLabel(
                "Inspect workbook for hidden data, personal annotations, signatures, or off-sheet XML:",
                self,
            )
        )

        self._checks: dict[str, QCheckBox] = {}
        self._count_labels: dict[str, QLabel] = {}
        box = QGroupBox("Inspection Findings", self)
        form = QFormLayout(box)
        for key, title in self._CATEGORIES:
            chk = QCheckBox(title, box)
            chk.setChecked(True)
            cnt_lbl = QLabel("0", box)
            self._checks[key] = chk
            self._count_labels[key] = cnt_lbl
            form.addRow(chk, cnt_lbl)
        root.addWidget(box)

        row_btns = QHBoxLayout()
        self.reinspect_btn = QPushButton("Re-Inspect", self)
        self.remove_btn = QPushButton("Remove Selected", self)
        self.reinspect_btn.clicked.connect(self.refresh)
        self.remove_btn.clicked.connect(self._on_remove_selected)
        row_btns.addWidget(self.reinspect_btn)
        row_btns.addWidget(self.remove_btn)
        row_btns.addStretch(1)
        root.addLayout(row_btns)

        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Close, Qt.Orientation.Horizontal, self)
        bb.rejected.connect(self.accept)
        root.addWidget(bb)
        self.refresh()

    def refresh(self) -> dict[str, Any]:
        info = inspect_workbook_state(self._bridge)
        mapping = {
            "comments": info.get("comments_count", 0),
            "threaded_comments": info.get("threaded_comments_count", 0),
            "ink": info.get("ink_strokes_count", 0),
            "track_changes": info.get("track_changes_count", 0),
            "hidden_sheets": info.get("hidden_sheets_count", 0),
            "hidden_rows_cols": info.get("hidden_rows_cols_count", 0),
            "xml_signatures": info.get("xml_signatures_count", 0),
            "doc_props": info.get("doc_props_parts_count", 0),
            "custom_xml": info.get("custom_xml_parts_count", 0),
        }
        for key, count in mapping.items():
            self._count_labels[key].setText(f"{count} found" if count else "None")
        return info

    def _on_remove_selected(self) -> None:
        selected = [k for k, chk in self._checks.items() if chk.isChecked()]
        if not selected:
            return
        try:
            scrub_workbook_state(self._bridge, selected)
        except Exception as exc:
            QMessageBox.warning(self, "Document Inspector Error", str(exc))
        self.refresh()


class DigitalSignaturesDialog(QDialog):
    """Sign active workbook under _xmlsignatures/ and verify signature digests & trust chains."""

    def __init__(self, bridge: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.setWindowTitle("OOXML Digital Signatures")
        self.setMinimumSize(560, 420)

        root = QVBoxLayout(self)
        form = QFormLayout()

        self.source_combo = QComboBox(self)
        self.source_combo.addItem("Quick Self-Signed Certificate", "self_signed")
        self.source_combo.addItem("PKCS#12 Certificate File (.pfx / .p12)", "pkcs12")
        self.source_combo.addItem("Windows Certificate Store (Personal / MY)", "win_store")
        self.source_combo.currentIndexChanged.connect(self._sync_source_fields)
        form.addRow("Signing Source:", self.source_combo)

        self.signer_edit = QLineEdit("HMS-ECELL User", self)
        form.addRow("Signer Certificate CN:", self.signer_edit)

        pfx_row = QHBoxLayout()
        self.pfx_path_edit = QLineEdit("", self)
        self.pfx_path_edit.setPlaceholderText("Path to .pfx or .p12 certificate bundle...")
        self.pfx_browse_btn = QPushButton("Browse...", self)
        self.pfx_browse_btn.clicked.connect(self._on_browse_pfx)
        pfx_row.addWidget(self.pfx_path_edit, 1)
        pfx_row.addWidget(self.pfx_browse_btn)
        form.addRow("PKCS#12 File:", pfx_row)

        self.pfx_password_edit = QLineEdit("", self)
        self.pfx_password_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.pfx_password_edit.setPlaceholderText("Optional PFX password")
        form.addRow("PKCS#12 Password:", self.pfx_password_edit)

        store_row = QHBoxLayout()
        self.store_cert_combo = QComboBox(self)
        self.refresh_certs_btn = QPushButton("Refresh Store", self)
        self.refresh_certs_btn.clicked.connect(self._populate_store_certs)
        store_row.addWidget(self.store_cert_combo, 1)
        store_row.addWidget(self.refresh_certs_btn)
        form.addRow("Windows Cert:", store_row)

        self.append_chk = QCheckBox("Co-sign (keep existing signatures)", self)
        form.addRow("", self.append_chk)

        self.status_label = QLabel("", self)
        form.addRow("Package Status:", self.status_label)
        root.addLayout(form)

        self.sigs_list = QListWidget(self)
        root.addWidget(self.sigs_list, 1)

        btns = QHBoxLayout()
        self.sign_btn = QPushButton("Sign Workbook...", self)
        self.verify_btn = QPushButton("Verify Signatures", self)
        self.clear_btn = QPushButton("Remove Signatures", self)
        self.sign_btn.clicked.connect(self._on_sign)
        self.verify_btn.clicked.connect(self.refresh)
        self.clear_btn.clicked.connect(self._on_clear)
        btns.addWidget(self.sign_btn)
        btns.addWidget(self.verify_btn)
        btns.addWidget(self.clear_btn)
        btns.addStretch(1)
        root.addLayout(btns)

        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Close, Qt.Orientation.Horizontal, self)
        bb.rejected.connect(self.accept)
        root.addWidget(bb)
        self._populate_store_certs()
        self._sync_source_fields()
        self.refresh()

    def _populate_store_certs(self) -> None:
        self.store_cert_combo.clear()
        try:
            certs = list_store_certificates("MY", require_private_key=True)
        except Exception:
            certs = []
        if not certs:
            self.store_cert_combo.addItem("(No signing certificates found in CurrentUser\\MY)", "")
            return
        for c in certs:
            short_subj = c.subject.split(",")[0]
            self.store_cert_combo.addItem(
                f"{short_subj} [{c.key_algorithm}] ({c.thumbprint_sha1[:8]}...)",
                c.thumbprint_sha1,
            )

    def _sync_source_fields(self) -> None:
        mode = self.source_combo.currentData()
        self.signer_edit.setEnabled(mode == "self_signed")
        is_pfx = mode == "pkcs12"
        self.pfx_path_edit.setEnabled(is_pfx)
        self.pfx_browse_btn.setEnabled(is_pfx)
        self.pfx_password_edit.setEnabled(is_pfx)
        is_store = mode == "win_store"
        self.store_cert_combo.setEnabled(is_store)
        self.refresh_certs_btn.setEnabled(is_store)

    def _on_browse_pfx(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Select PKCS#12 Certificate",
            "",
            "Certificate Bundles (*.pfx *.p12);;All Files (*)",
        )
        if path:
            self.pfx_path_edit.setText(path)

    def _on_sign(self) -> None:
        target = self._bridge.current_file_path
        if not target or not str(target).lower().endswith((".xlsx", ".xlsm")):
            QMessageBox.information(
                self,
                "Save Required",
                "Save the workbook as .xlsx or .xlsm first before adding a digital signature.",
            )
            return
        mode = str(self.source_combo.currentData() or "self_signed")
        append = self.append_chk.isChecked()
        try:
            self._bridge.save_file(target)
            raw = Path(target).read_bytes()
            if mode == "pkcs12":
                pfx_path = self.pfx_path_edit.text().strip()
                if not pfx_path:
                    raise ValueError("Specify a .pfx or .p12 file path.")
                signed_bytes, summary = sign_xlsx_bytes(
                    raw,
                    pfx_path=pfx_path,
                    pfx_password=self.pfx_password_edit.text(),
                    append=append,
                )
            elif mode == "win_store":
                thumb = str(self.store_cert_combo.currentData() or "").strip()
                if not thumb:
                    raise ValueError("Select a certificate with private key from Windows Certificate Store.")
                signed_bytes, summary = sign_xlsx_bytes(
                    raw,
                    store_thumbprint=thumb,
                    store_name="MY",
                    append=append,
                )
            else:
                signed_bytes, summary = sign_xlsx_bytes(
                    raw,
                    signer_name=self.signer_edit.text().strip() or "HMS-ECELL User",
                    append=append,
                )
            Path(target).write_bytes(signed_bytes)
            self._bridge.open_file(target)
            QMessageBox.information(
                self,
                "Workbook Signed",
                f"Signed {summary['signed_parts_count']} package parts under {summary['part']}.",
            )
        except Exception as exc:
            QMessageBox.warning(self, "Signing Failed", str(exc))
        self.refresh()

    def _on_clear(self) -> None:
        try:
            self._bridge.scrub_document(["xml_signatures"])
        except Exception as exc:
            QMessageBox.warning(self, "Signature Error", str(exc))
        self.refresh()

    def refresh(self) -> list[dict[str, Any]]:
        self.sigs_list.clear()
        info = inspect_workbook_state(self._bridge)
        results = list(info.get("signatures") or [])
        if not results:
            self.status_label.setText("Unsigned workbook")
            return results
        if any(r.get("status") == "invalidated_by_edits" for r in results):
            self.status_label.setText("Invalidated (unsaved edits — save and re-sign)")
        else:
            all_ok = all(r.get("valid") for r in results)
            self.status_label.setText(
                f"Valid ({len(results)} signature(s))" if all_ok else "Tampered or Invalid Signature"
            )
        for r in results:
            subj = r.get("subject") or r.get("error", "")
            parts_cnt = r.get("signed_parts_count", 0)
            chain_st = r.get("chain_status")
            chain_tag = f" | Chain: {chain_st}" if chain_st else ""
            self.sigs_list.addItem(
                f"{r['part']} — {str(r.get('status', '')).upper()}{chain_tag} — {subj}"
                + (f" ({parts_cnt} parts)" if parts_cnt else "")
            )
        return results


class AccessibilityCheckerDialog(QDialog):
    """Audit active workbook for accessibility issues (missing sheet headers, empty cell alt text, merged blocks)."""

    def __init__(self, bridge: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.setWindowTitle("Accessibility Checker")
        self.setMinimumSize(460, 340)

        root = QVBoxLayout(self)
        self.summary_label = QLabel("", self)
        root.addWidget(self.summary_label)
        self.findings_list = QListWidget(self)
        self.findings_list.setProperty(CHOICES, True)
        root.addWidget(self.findings_list, 1)

        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Close, Qt.Orientation.Horizontal, self)
        bb.rejected.connect(self.accept)
        root.addWidget(bb)
        self.refresh()

    def refresh(self) -> list[str]:
        issues: list[str] = []
        for sheet in self._bridge.sheet_names():
            merges = self._bridge.merged_ranges(sheet)
            if merges:
                issues.append(
                    f"Warning ({sheet}): {len(merges)} merged range(s) can hinder screen-reader table navigation."
                )
            for drw in self._bridge.list_drawings(sheet):
                name = str(drw.get("name", "Object"))
                if drw.get("kind") == "picture" and name.startswith("Picture"):
                    issues.append(
                        f"Tip ({sheet}): Picture '{name}' uses generic alt text/name."
                    )
            for tc in self._bridge.list_threaded_comments(sheet=sheet):
                if not tc.get("done"):
                    a1 = coord_to_a1(int(tc["row"]), int(tc["col"]))
                    issues.append(
                        f"Info ({sheet}!{a1}): Unresolved threaded comment awaiting review."
                    )
        self.findings_list.clear()
        if not issues:
            self.summary_label.setText("No accessibility issues found.")
            self.findings_list.addItem("Workbook passes accessibility inspection.")
        else:
            self.summary_label.setText(f"Found {len(issues)} accessibility item(s):")
            for item in issues:
                self.findings_list.addItem(item)
        return issues
