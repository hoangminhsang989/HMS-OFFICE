"""Co-Authoring, LAN Shared Workbook & Track Changes Review Dialogs."""

from __future__ import annotations

import os
import socket
import threading
from pathlib import Path
from typing import Any, Callable

from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from hms_excel.collab import (
    CoAuthorController,
    LAN_DISCOVERY_PORT,
    generate_session_token,
    is_lan_shareable_workbook,
    scan_lan_sessions,
)


def _default_machine_user_name() -> str:
    try:
        user = os.environ.get("USERNAME") or os.environ.get("USER") or ""
        host = socket.gethostname() or ""
        if user and host:
            return f"{user}@{host}"
        return user or host or "User"
    except Exception:
        return "User"


class SharedLanOpenDialog(QDialog):
    """Prompt shown on PC 2+ when opening a LAN workbook with an active or stale Host lock."""

    def __init__(
        self,
        file_name: str,
        *,
        host_name: str = "Máy chủ",
        machine_name: str = "",
        peer_count: int = 1,
        host_alive: bool = True,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._choice: str = "cancel"
        self._host_alive: bool = bool(host_alive)
        self.setWindowTitle(f"Mở file dùng chung mạng LAN — {file_name}")
        self.setMinimumWidth(490)
        self.setModal(True)

        root = QVBoxLayout(self)
        root.setSpacing(10)

        if self._host_alive:
            host_desc = f"{host_name} ({machine_name})" if machine_name and machine_name != host_name else host_name
            headline = QLabel(
                f"File <b>{file_name}</b> hiện đang được máy <b>{host_desc}</b> mở làm Máy chủ "
                f"({max(1, int(peer_count))} máy đang kết nối).",
                self,
            )
            sub = QLabel(
                "Vui lòng chọn chế độ mở file bên dưới:\n"
                "• Chọn 1 nếu bạn muốn cùng chỉnh sửa trực tiếp (Máy chủ sẽ nhận thông báo xác nhận).\n"
                "• Chọn 2 nếu bạn chỉ cần xem nội dung an toàn mà không làm thay đổi dữ liệu.",
                self,
            )
        else:
            headline = QLabel(
                f"File <b>{file_name}</b> có dấu khóa cũ từ <b>{host_name}</b> nhưng Máy chủ hiện không còn phản hồi.",
                self,
            )
            sub = QLabel(
                "Bạn có thể nhận quyền làm Máy chủ mới để tiếp tục sửa và chia sẻ cho mạng LAN, "
                "hoặc mở ở chế độ Chỉ đọc.",
                self,
            )
        headline.setWordWrap(True)
        sub.setWordWrap(True)
        root.addWidget(headline)
        root.addWidget(sub)

        btns = QVBoxLayout()
        btns.setSpacing(6)
        if self._host_alive:
            self.request_coedit_btn = QPushButton(
                "1. Xin quyền cùng chỉnh sửa (Chờ Máy chủ xác nhận)",
                self,
            )
            self.request_coedit_btn.setObjectName("primaryBtn")
            self.request_coedit_btn.setMinimumHeight(34)
            self.request_coedit_btn.clicked.connect(lambda: self._pick("request_coedit"))
        else:
            self.request_coedit_btn = QPushButton(
                "1. Nhận làm Máy chủ mới để chỉnh sửa (Takeover Host)",
                self,
            )
            self.request_coedit_btn.setObjectName("primaryBtn")
            self.request_coedit_btn.setMinimumHeight(34)
            self.request_coedit_btn.clicked.connect(lambda: self._pick("takeover_host"))

        self.read_only_btn = QPushButton("2. Chọn chỉ đọc file (Read-Only)", self)
        self.read_only_btn.setMinimumHeight(32)
        self.read_only_btn.clicked.connect(lambda: self._pick("read_only"))

        self.cancel_btn = QPushButton("Hủy mở", self)
        self.cancel_btn.clicked.connect(lambda: self._pick("cancel"))

        btns.addWidget(self.request_coedit_btn)
        btns.addWidget(self.read_only_btn)
        btns.addWidget(self.cancel_btn)
        root.addLayout(btns)

    def _pick(self, choice: str) -> None:
        self._choice = choice
        if choice == "cancel":
            self.reject()
        else:
            self.accept()

    def selected_choice(self) -> str:
        return self._choice


class HostApprovalDialog(QDialog):
    """Confirmation dialog on Host PC when a LAN user requests Co-Editing access."""

    def __init__(
        self,
        *,
        file_name: str,
        requester_name: str,
        requester_host: str = "",
        requester_ip: str = "",
        via_udp: bool = False,
        has_share_token: bool = False,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._decision: str = "deny"
        self.setWindowTitle("Xác nhận quyền cùng chỉnh sửa (Mạng LAN)")
        self.setMinimumWidth(490)
        self.setModal(True)

        root = QVBoxLayout(self)
        root.setSpacing(10)

        host_parts = [p for p in (requester_host.strip(), requester_ip.strip()) if p]
        host_label = " / ".join(dict.fromkeys(host_parts))
        from_txt = (
            f"<b>{requester_name}</b> (từ <code>{host_label}</code>)"
            if host_label
            else f"<b>{requester_name}</b>"
        )
        source_txt = (
            "Nguồn kết nối: <b>Quét UDP mạng LAN</b> (chưa xác thực qua file trong thư mục dùng chung)."
            if (via_udp and not has_share_token)
            else "Nguồn kết nối: <b>Mở trực tiếp file dùng chung</b> trên thư mục mạng LAN."
        )
        msg = QLabel(
            f"Máy khách {from_txt} đang xin quyền <b>cùng chỉnh sửa</b> file <b>{file_name or 'hiện tại'}</b>.",
            self,
        )
        msg.setWordWrap(True)
        root.addWidget(msg)

        prov = QLabel(source_txt, self)
        prov.setWordWrap(True)
        root.addWidget(prov)

        hint = QLabel(
            "Khi bạn cho phép, mọi thay đổi ô, định dạng, gộp ô, độ rộng cột/hàng sẽ đồng bộ "
            "trực tiếp hai chiều trong thời gian thực.",
            self,
        )
        hint.setWordWrap(True)
        root.addWidget(hint)

        self.remember_chk = QCheckBox("Ghi nhớ cho máy này trong phiên làm việc hiện tại", self)
        root.addWidget(self.remember_chk)

        row = QHBoxLayout()
        self.approve_btn = QPushButton("Cho phép cùng chỉnh sửa", self)
        self.approve_btn.setObjectName("primaryBtn")
        self.read_only_btn = QPushButton("Chỉ cho đọc (Read-Only)", self)
        self.deny_btn = QPushButton("Từ chối", self)
        self.approve_btn.clicked.connect(lambda: self._pick("approve"))
        self.read_only_btn.clicked.connect(lambda: self._pick("readonly"))
        self.deny_btn.clicked.connect(lambda: self._pick("deny"))
        row.addWidget(self.approve_btn)
        row.addWidget(self.read_only_btn)
        row.addWidget(self.deny_btn)
        root.addLayout(row)

    def _pick(self, decision: str) -> None:
        self._decision = decision
        self.accept()

    def decision(self) -> str:
        return self._decision

    def remember_machine(self) -> bool:
        return self.remember_chk.isChecked()


class CoAuthorTrackChangesDialog(QDialog):
    """Unified Co-Authoring WebSocket Hub/Client, LAN Discovery, Access Control, and Track Changes pane."""

    def __init__(
        self,
        bridge: Any,
        controller: CoAuthorController,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._ctrl = controller
        self._last_local_bind_ip: str = "127.0.0.1"
        self._lan_scanner: Callable[..., list[dict[str, Any]]] | None = None
        self._lan_discovery_port: int = LAN_DISCOVERY_PORT
        self.setWindowTitle("Co-Authoring, LAN Sharing & Track Changes")
        self.setMinimumSize(740, 620)

        root = QVBoxLayout(self)

        # ---- Co-Authoring WebSocket & LAN section ----
        collab_box = QGroupBox("Real-Time Co-Authoring (LAN / Localhost WebSocket)", self)
        cf = QFormLayout(collab_box)

        self.name_edit = QLineEdit("User", collab_box)
        self.host_edit = QLineEdit("127.0.0.1", collab_box)
        self.url_edit = QLineEdit("", collab_box)
        self.url_edit.setPlaceholderText("ws://127.0.0.1:PORT/collab or wss://LAN-IP:PORT/collab")
        self.tls_chk = QCheckBox("Enable TLS encryption (wss://)", collab_box)
        self.lan_share_chk = QCheckBox(
            "Chia sẻ rộng trong mạng LAN (Bind 0.0.0.0 + phát hiện UDP)", collab_box
        )
        self.lan_share_chk.toggled.connect(self._on_lan_share_toggled)
        self.require_approval_chk = QCheckBox(
            "Yêu cầu Máy chủ xác nhận khi có máy khác xin cùng chỉnh sửa", collab_box
        )
        self.restrict_share_peers_chk = QCheckBox(
            "Chỉ nhận kết nối từ máy mở đúng file dùng chung (từ chối khách quét UDP)", collab_box
        )

        self.conflict_mode_combo = QComboBox(collab_box)
        self.conflict_mode_combo.addItem("Last Writer Wins (Auto)", "last_writer_wins")
        self.conflict_mode_combo.addItem("Prompt / Resolve Manually", "manual")
        self.conflict_mode_combo.currentIndexChanged.connect(self._on_conflict_mode_changed)

        self.lan_urls_edit = QLineEdit("", collab_box)
        self.lan_urls_edit.setReadOnly(True)
        self.lan_urls_edit.setPlaceholderText("Địa chỉ LAN cho các máy khác sẽ hiện tại đây khi đang làm Máy chủ")

        cf.addRow("Your Name:", self.name_edit)
        cf.addRow("Host Bind IP:", self.host_edit)
        cf.addRow("Session URL:", self.url_edit)
        cf.addRow("LAN URLs:", self.lan_urls_edit)
        cf.addRow("Transport Security:", self.tls_chk)
        cf.addRow("LAN Mode:", self.lan_share_chk)
        cf.addRow("Access Control:", self.require_approval_chk)
        cf.addRow("Share Guard:", self.restrict_share_peers_chk)
        cf.addRow("Conflict Policy:", self.conflict_mode_combo)

        cbtns = QHBoxLayout()
        self.host_btn = QPushButton("Host Session", collab_box)
        self.share_active_file_btn = QPushButton("Chia sẻ File hiện tại (LAN)", collab_box)
        self.join_btn = QPushButton("Join Session", collab_box)
        self.disconnect_btn = QPushButton("Disconnect", collab_box)
        self.host_btn.clicked.connect(self._on_host)
        self.share_active_file_btn.clicked.connect(self._on_share_active_file)
        self.join_btn.clicked.connect(self._on_join)
        self.disconnect_btn.clicked.connect(self._on_disconnect)
        cbtns.addWidget(self.host_btn)
        cbtns.addWidget(self.share_active_file_btn)
        cbtns.addWidget(self.join_btn)
        cbtns.addWidget(self.disconnect_btn)
        cbtns.addStretch(1)
        cf.addRow(cbtns)

        self.collab_status_label = QLabel("Disconnected", collab_box)
        self.collab_status_label.setWordWrap(True)
        cf.addRow("Status:", self.collab_status_label)

        self.peers_list = QListWidget(collab_box)
        self.peers_list.setMaximumHeight(58)
        cf.addRow("Connected Peers:", self.peers_list)
        root.addWidget(collab_box)

        # ---- LAN Discovery & Pending Host Approvals ----
        lan_split = QHBoxLayout()

        lan_scan_box = QGroupBox("Quét các file đang chia sẻ trong mạng LAN", self)
        lsl = QVBoxLayout(lan_scan_box)
        lsl_top = QHBoxLayout()
        self.scan_lan_btn = QPushButton("Quét mạng LAN", lan_scan_box)
        self.join_scanned_btn = QPushButton("Xin vào (Cùng sửa)", lan_scan_box)
        self.scan_lan_btn.clicked.connect(self._on_scan_lan_clicked)
        self.join_scanned_btn.clicked.connect(self._on_join_scanned)
        lsl_top.addWidget(self.scan_lan_btn)
        lsl_top.addWidget(self.join_scanned_btn)
        lsl_top.addStretch(1)
        lsl.addLayout(lsl_top)

        self.lan_sessions_table = QTableWidget(0, 4, lan_scan_box)
        self.lan_sessions_table.setHorizontalHeaderLabels(
            ["Tên File", "Máy chủ", "Số người", "URL"]
        )
        self.lan_sessions_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.lan_sessions_table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.lan_sessions_table.setMaximumHeight(92)
        self.lan_sessions_table.itemDoubleClicked.connect(lambda _it: self._on_join_scanned())
        lsl.addWidget(self.lan_sessions_table)
        lan_split.addWidget(lan_scan_box, 1)

        requests_box = QGroupBox("Yêu cầu xin quyền chỉnh sửa (Máy chủ)", self)
        rql = QVBoxLayout(requests_box)
        rq_top = QHBoxLayout()
        self.approve_req_btn = QPushButton("Cho phép", requests_box)
        self.readonly_req_btn = QPushButton("Chỉ đọc", requests_box)
        self.deny_req_btn = QPushButton("Từ chối", requests_box)
        self.remember_req_chk = QCheckBox("Ghi nhớ máy", requests_box)
        self.approve_req_btn.clicked.connect(lambda: self._respond_selected_request("approve"))
        self.readonly_req_btn.clicked.connect(lambda: self._respond_selected_request("readonly"))
        self.deny_req_btn.clicked.connect(lambda: self._respond_selected_request("deny"))
        rq_top.addWidget(self.approve_req_btn)
        rq_top.addWidget(self.readonly_req_btn)
        rq_top.addWidget(self.deny_req_btn)
        rq_top.addWidget(self.remember_req_chk)
        rql.addLayout(rq_top)

        self.pending_requests_table = QTableWidget(0, 4, requests_box)
        self.pending_requests_table.setHorizontalHeaderLabels(
            ["Người dùng", "Máy / IP", "Nguồn vào", "Peer ID"]
        )
        self.pending_requests_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.pending_requests_table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.pending_requests_table.setMaximumHeight(92)
        rql.addWidget(self.pending_requests_table)
        lan_split.addWidget(requests_box, 1)

        root.addLayout(lan_split)

        # ---- Pending Manual Conflicts ----
        conf_row = QHBoxLayout()
        self.conflicts_combo = QComboBox(self)
        self.keep_local_btn = QPushButton("Keep Mine", self)
        self.take_remote_btn = QPushButton("Accept Remote", self)
        self.keep_local_btn.clicked.connect(lambda: self._resolve_selected_conflict(True))
        self.take_remote_btn.clicked.connect(lambda: self._resolve_selected_conflict(False))
        conf_row.addWidget(QLabel("Conflicts:", self))
        conf_row.addWidget(self.conflicts_combo, 1)
        conf_row.addWidget(self.keep_local_btn)
        conf_row.addWidget(self.take_remote_btn)
        root.addLayout(conf_row)

        # ---- Track Changes section ----
        tc_box = QGroupBox("Track Changes History", self)
        tcl = QVBoxLayout(tc_box)
        top_tc = QHBoxLayout()
        self.track_enabled_chk = QCheckBox("Record cell edits in Track Changes log", tc_box)
        self.track_enabled_chk.toggled.connect(self._on_track_toggled)
        self.accept_sel_btn = QPushButton("Accept", tc_box)
        self.reject_sel_btn = QPushButton("Reject", tc_box)
        self.accept_all_btn = QPushButton("Accept All", tc_box)
        self.reject_all_btn = QPushButton("Reject All", tc_box)
        self.export_report_btn = QPushButton("Export Report", tc_box)
        self.accept_sel_btn.clicked.connect(self._on_accept_selected)
        self.reject_sel_btn.clicked.connect(self._on_reject_selected)
        self.accept_all_btn.clicked.connect(self._on_accept_all)
        self.reject_all_btn.clicked.connect(self._on_reject_all)
        self.export_report_btn.clicked.connect(self._on_export_report)
        top_tc.addWidget(self.track_enabled_chk)
        top_tc.addStretch(1)
        top_tc.addWidget(self.accept_sel_btn)
        top_tc.addWidget(self.reject_sel_btn)
        top_tc.addWidget(self.accept_all_btn)
        top_tc.addWidget(self.reject_all_btn)
        top_tc.addWidget(self.export_report_btn)
        tcl.addLayout(top_tc)

        self.changes_table = QTableWidget(0, 6, tc_box)
        self.changes_table.setHorizontalHeaderLabels(
            ["ID", "Sheet!Ref", "Old Value", "New Value", "Author", "Status"]
        )
        self.changes_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.changes_table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        tcl.addWidget(self.changes_table)
        root.addWidget(tc_box, 1)

        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Close, Qt.Orientation.Horizontal, self)
        bb.rejected.connect(self.accept)
        root.addWidget(bb)

        self._ctrl.session_changed.connect(self.refresh)
        self._ctrl.peers_changed.connect(lambda _p: self.refresh())
        self._ctrl.conflict_detected.connect(lambda _c: self.refresh())
        self._ctrl.access_requested.connect(lambda *_a: self.refresh())
        self._ctrl.access_decision_received.connect(lambda *_a: self.refresh())
        self._bridge.cells_changed.connect(lambda _s: self.refresh())
        self._bridge.track_changes_changed.connect(self.refresh)
        self.refresh()

    def set_lan_scanner(
        self,
        scanner: Callable[..., list[dict[str, Any]]] | None,
        *,
        discovery_port: int = LAN_DISCOVERY_PORT,
    ) -> None:
        """Install an optional custom scanner callback (used for hermetic LAN tests)."""
        self._lan_scanner = scanner
        self._lan_discovery_port = int(discovery_port)

    def _on_lan_share_toggled(self, checked: bool) -> None:
        if checked:
            cur = self.host_edit.text().strip()
            if cur and cur != "0.0.0.0":
                self._last_local_bind_ip = cur
            self.host_edit.setText("0.0.0.0")
            self.tls_chk.setChecked(True)
            self.require_approval_chk.setChecked(True)
        else:
            if self.host_edit.text().strip() == "0.0.0.0":
                self.host_edit.setText(self._last_local_bind_ip or "127.0.0.1")

    def _on_conflict_mode_changed(self) -> None:
        self._ctrl.set_conflict_mode(str(self.conflict_mode_combo.currentData()))

    def _on_host(self) -> None:
        try:
            lan_on = self.lan_share_chk.isChecked()
            bind_host = self.host_edit.text().strip() or ("0.0.0.0" if lan_on else "127.0.0.1")
            tok = generate_session_token() if (lan_on or bind_host == "0.0.0.0") else None
            url = self._ctrl.start_host(
                host=bind_host,
                port=0,
                display_name=self.name_edit.text().strip() or "Host",
                tls=self.tls_chk.isChecked(),
                require_approval=self.require_approval_chk.isChecked(),
                session_token=tok,
                restrict_to_share_peers=bool(tok and self.restrict_share_peers_chk.isChecked()),
                udp_announce=lan_on or bind_host == "0.0.0.0",
            )
            self.url_edit.setText(url)
        except Exception as exc:
            QMessageBox.warning(self, "Co-Author Error", str(exc))
        self.refresh()

    def _on_share_active_file(self) -> None:
        cur_path = self._bridge.current_file_path
        self.lan_share_chk.setChecked(True)
        self.tls_chk.setChecked(True)
        try:
            if cur_path and is_lan_shareable_workbook(cur_path):
                url = self._ctrl.start_lan_file_host(
                    Path(cur_path),
                    display_name=self.name_edit.text().strip() or _default_machine_user_name(),
                    tls=True,
                    require_approval=self.require_approval_chk.isChecked(),
                    udp_announce=True,
                )
            else:
                tok = generate_session_token()
                url = self._ctrl.start_host(
                    host="0.0.0.0",
                    port=0,
                    display_name=self.name_edit.text().strip() or _default_machine_user_name(),
                    tls=True,
                    require_approval=self.require_approval_chk.isChecked(),
                    session_token=tok,
                    restrict_to_share_peers=self.restrict_share_peers_chk.isChecked(),
                    udp_announce=True,
                )
            self.url_edit.setText(url)
        except Exception as exc:
            QMessageBox.warning(self, "LAN Share Error", str(exc))
        self.refresh()

    def _on_join(self) -> None:
        url = self.url_edit.text().strip()
        if not url:
            QMessageBox.information(self, "Join Session", "Enter a ws:// or wss:// URL to join.")
            return
        try:
            self._ctrl.join_session(
                url,
                display_name=self.name_edit.text().strip() or "Guest",
                request_approval=True,
            )
        except Exception as exc:
            QMessageBox.warning(self, "Join Failed", str(exc))
        self.refresh()

    def _on_disconnect(self) -> None:
        self._ctrl.disconnect_session(announce_close=self._ctrl.is_hosting, saved=not self._bridge.is_dirty)
        self.refresh()

    def _populate_lan_sessions_table(self, entries: list[dict[str, Any]]) -> list[dict[str, Any]]:
        self.lan_sessions_table.setRowCount(len(entries))
        for r_idx, info in enumerate(entries):
            scheme = "wss" if info.get("tls") else "ws"
            ip = str(info.get("host_ip") or info.get("source_ip") or "127.0.0.1")
            port = int(info.get("port") or 0)
            url = str(info.get("url") or (f"{scheme}://{ip}:{port}/collab" if port > 0 else ""))
            vals = [
                str(info.get("file_name") or "Workbook"),
                str(info.get("host_name") or "Host"),
                str(info.get("peer_count") or 1),
                url,
            ]
            for c_idx, txt in enumerate(vals):
                it = QTableWidgetItem(txt)
                it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEditable)
                if c_idx == 0:
                    it.setData(Qt.ItemDataRole.UserRole, {**info, "url": url})
                self.lan_sessions_table.setItem(r_idx, c_idx, it)
        return entries

    def _on_scan_lan_clicked(self) -> None:
        if self._lan_scanner is not None:
            self.scan_lan_sessions_ui()
            return
        self.scan_lan_btn.setEnabled(False)
        port = self._lan_discovery_port
        result_box: list[list[dict[str, Any]]] = []

        def _bg() -> None:
            try:
                found = list(scan_lan_sessions(timeout=0.35, discovery_port=port))
            except Exception:
                found = []
            result_box.append(found)
            QTimer.singleShot(0, self, lambda: _apply())

        def _apply() -> None:
            self.scan_lan_btn.setEnabled(True)
            entries = result_box[0] if result_box else []
            self._populate_lan_sessions_table(entries)

        threading.Thread(target=_bg, daemon=True, name="hms-lan-scan").start()

    def scan_lan_sessions_ui(self) -> list[dict[str, Any]]:
        """Discover LAN shared workbooks over UDP and populate the scanner table."""
        fn = self._lan_scanner or scan_lan_sessions
        try:
            entries = list(fn(timeout=0.35, discovery_port=self._lan_discovery_port))
        except Exception:
            entries = []
        return self._populate_lan_sessions_table(entries)

    def _on_join_scanned(self) -> None:
        row = self.lan_sessions_table.currentRow()
        if row < 0:
            if self.lan_sessions_table.rowCount() > 0:
                row = 0
            else:
                return
        item0 = self.lan_sessions_table.item(row, 0)
        url_item = self.lan_sessions_table.item(row, 3)
        meta = item0.data(Qt.ItemDataRole.UserRole) if item0 is not None else {}
        url = str((meta or {}).get("url") or (url_item.text() if url_item else "")).strip()
        if not url:
            return
        self.url_edit.setText(url)
        try:
            self._ctrl.join_session(
                url,
                display_name=self.name_edit.text().strip() or _default_machine_user_name(),
                tls_cert_sha256=(meta or {}).get("cert_sha256") or None,
                session_token=(meta or {}).get("session_token"),
                request_approval=True,
                host_name=str((meta or {}).get("host_name") or ""),
            )
        except Exception as exc:
            QMessageBox.warning(self, "Join Failed", str(exc))
        self.refresh()

    def _respond_selected_request(self, decision: str) -> None:
        row = self.pending_requests_table.currentRow()
        if row < 0 and self.pending_requests_table.rowCount() > 0:
            row = 0
        if row < 0:
            return
        pid_item = self.pending_requests_table.item(row, 3)
        if pid_item is None:
            return
        pid = pid_item.text().strip()
        if not pid:
            return
        self._ctrl.respond_access_request(
            pid,
            decision,
            remember_machine=self.remember_req_chk.isChecked(),
        )
        self.refresh()

    def _resolve_selected_conflict(self, keep_local: bool) -> None:
        cid = self.conflicts_combo.currentData()
        if cid:
            self._ctrl.resolve_conflict(str(cid), keep_local=keep_local)
            self.refresh()

    def _on_track_toggled(self, checked: bool) -> None:
        author = self.name_edit.text().strip() or "User"
        try:
            self._bridge.set_change_tracking_enabled(checked, author=author)
        except Exception as exc:
            QMessageBox.warning(self, "Track Changes Error", str(exc))
        self.refresh()

    def _selected_change_id(self) -> int | None:
        row = self.changes_table.currentRow()
        if row < 0:
            return None
        item = self.changes_table.item(row, 0)
        return int(item.text()) if item is not None else None

    def _on_accept_selected(self) -> None:
        cid = self._selected_change_id()
        if cid is not None:
            try:
                self._bridge.accept_change(cid)
            except Exception as exc:
                QMessageBox.warning(self, "Track Changes Error", str(exc))
            self.refresh()

    def _on_reject_selected(self) -> None:
        cid = self._selected_change_id()
        if cid is not None:
            try:
                self._bridge.reject_change(cid)
            except Exception as exc:
                QMessageBox.warning(self, "Track Changes Error", str(exc))
            self.refresh()

    def _on_accept_all(self) -> None:
        try:
            self._bridge.accept_all_changes()
        except Exception as exc:
            QMessageBox.warning(self, "Track Changes Error", str(exc))
        self.refresh()

    def _on_reject_all(self) -> None:
        try:
            self._bridge.reject_all_changes()
        except Exception as exc:
            QMessageBox.warning(self, "Track Changes Error", str(exc))
        self.refresh()

    def _on_export_report(self) -> str:
        """Write Track Changes history and pending Conflicts into ``Audit_ChangeLog`` sheet."""
        sheet_name = "Audit_ChangeLog"
        try:
            existing_sheet = next(
                (s for s in self._bridge.sheet_names() if s.lower() == sheet_name.lower()),
                None,
            )
            if existing_sheet is None:
                self._bridge.add_sheet(sheet_name, switch=False)
            else:
                sheet_name = existing_sheet
            used = self._bridge.used_range(sheet_name)
            clear_edits: list[tuple[int, int, str]] = []
            if used is not None:
                (r0, c0), (r1, c1) = used
                for rr in range(r0, r1 + 1):
                    for cc in range(c0, c1 + 1):
                        clear_edits.append((rr, cc, ""))
                if clear_edits:
                    self._bridge.set_range_inputs(clear_edits, sheet=sheet_name)

            entries = self._bridge.list_change_log()
            conflicts = list(self._ctrl.conflicts)
            rows_edits: list[tuple[int, int, str]] = []
            headers = ("Kind", "ID", "Sheet!Ref", "Old / Local", "New / Remote", "Author", "Status")
            for c_idx, hdr in enumerate(headers):
                rows_edits.append((0, c_idx, hdr))

            row_cursor = 1
            for entry in entries:
                vals = (
                    "TrackChange",
                    str(entry["id"]),
                    f"{entry['sheet']}!{entry['ref']}",
                    str(entry.get("old_input") or ""),
                    str(entry["new_input"]),
                    str(entry["author"]),
                    str(entry["status"]),
                )
                for c_idx, txt in enumerate(vals):
                    rows_edits.append((row_cursor, c_idx, txt))
                row_cursor += 1

            for cf in conflicts:
                vals = (
                    "Conflict",
                    str(cf.conflict_id),
                    f"{cf.sheet}!R{cf.row + 1}C{cf.col + 1}",
                    str(cf.local_input),
                    str(cf.remote_input),
                    str(cf.remote_author),
                    f"pending (rev {cf.remote_rev})",
                )
                for c_idx, txt in enumerate(vals):
                    rows_edits.append((row_cursor, c_idx, txt))
                row_cursor += 1

            self._bridge.set_range_inputs(rows_edits, sheet=sheet_name)
        except Exception as exc:
            QMessageBox.warning(self, "Audit Report Error", str(exc))
            return ""
        return sheet_name

    def refresh(self) -> None:
        self.track_enabled_chk.blockSignals(True)
        self.track_enabled_chk.setChecked(self._bridge.is_change_tracking_enabled())
        self.track_enabled_chk.blockSignals(False)

        if self._ctrl.is_connected:
            if self._ctrl.is_hosting:
                mode = "Hosting"
            elif self._ctrl.is_pending_approval:
                mode = "Pending Approval"
            elif self._ctrl.is_approved:
                mode = "Connected (Co-Editing)"
            else:
                mode = f"Connected ({self._ctrl.access_state})"
            self.collab_status_label.setText(
                f"{mode} ({self._ctrl.session_url}) — {len(self._ctrl.all_peers)} peer(s)"
            )
            if self._ctrl.is_hosting:
                self.url_edit.setText(self._ctrl.session_url)
                self.lan_urls_edit.setText("  |  ".join(self._ctrl.lan_urls))
            else:
                self.lan_urls_edit.setText(self._ctrl.session_url)
        else:
            if self._bridge.is_read_only:
                self.collab_status_label.setText(
                    self._bridge.read_only_reason or "Read-Only"
                )
            else:
                self.collab_status_label.setText("Disconnected")
            self.lan_urls_edit.setText("")

        self.peers_list.clear()
        for peer in self._ctrl.all_peers:
            self.peers_list.addItem(
                f"{peer.get('display_name', 'Peer')} — {peer.get('sheet', 'Sheet1')} (R{int(peer.get('r0', 0))+1}C{int(peer.get('c0', 0))+1})"
            )

        reqs = self._ctrl.pending_access_requests
        self.pending_requests_table.setRowCount(len(reqs))
        for r_idx, req in enumerate(reqs):
            host_ip_lbl = (
                f"{req.machine_name} ({req.peer_ip})"
                if req.peer_ip and req.peer_ip != req.machine_name
                else (req.machine_name or req.peer_ip)
            )
            source_lbl = "Quét UDP" if (req.via_udp and not req.has_share_token) else "File LAN"
            vals = [req.display_name, host_ip_lbl, source_lbl, req.peer_id]
            for c_idx, txt in enumerate(vals):
                it = QTableWidgetItem(txt)
                it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.pending_requests_table.setItem(r_idx, c_idx, it)
        has_req = self._ctrl.is_hosting and len(reqs) > 0
        self.approve_req_btn.setEnabled(has_req)
        self.readonly_req_btn.setEnabled(has_req)
        self.deny_req_btn.setEnabled(has_req)

        self.conflicts_combo.clear()
        for cf in self._ctrl.conflicts:
            self.conflicts_combo.addItem(
                f"{cf.sheet}!R{cf.row + 1}C{cf.col + 1}: mine='{cf.local_input}' vs {cf.remote_author}='{cf.remote_input}'",
                cf.conflict_id,
            )
        has_conf = len(self._ctrl.conflicts) > 0
        self.keep_local_btn.setEnabled(has_conf)
        self.take_remote_btn.setEnabled(has_conf)

        entries = self._bridge.list_change_log()
        self.changes_table.setRowCount(len(entries))
        for r_idx, entry in enumerate(entries):
            vals = [
                str(entry["id"]),
                f"{entry['sheet']}!{entry['ref']}",
                str(entry.get("old_input") or ""),
                str(entry["new_input"]),
                str(entry["author"]),
                str(entry["status"]),
            ]
            for c_idx, txt in enumerate(vals):
                it = QTableWidgetItem(txt)
                it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.changes_table.setItem(r_idx, c_idx, it)
