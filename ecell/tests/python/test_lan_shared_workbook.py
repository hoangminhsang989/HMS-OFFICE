"""Unit and end-to-end tests for Multi-PC LAN Shared Workbook & Approval Co-Authoring."""

from __future__ import annotations

import gc
import json
import socket
import threading
import time
from pathlib import Path

from PySide6.QtWidgets import QApplication
import pytest

from hms_excel.bridge import WorkbookBridge
from hms_excel.collab.lan_share import (
    LOCK_HEARTBEAT_TTL_SEC,
    LanDiscoveryBeacon,
    LanHostLock,
    canonical_path_key,
    claim_sidecar_lock,
    detect_lan_ipv4_addresses,
    generate_session_token,
    is_lan_shareable_workbook,
    is_lock_alive,
    is_network_path,
    read_sidecar_lock,
    refresh_sidecar_heartbeat,
    release_sidecar_lock,
    scan_lan_sessions,
    sidecar_lock_path,
)


@pytest.fixture()
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication(["hms-ecell-lan-test"])
    yield app


def _unused_tcp_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def test_lan_sidecar_lock_lifecycle_crash_takeover_and_udp_privacy(tmp_path: Path) -> None:
    wb_path = tmp_path / "BaoCaoLAN.xlsx"
    wb_path.write_bytes(b"placeholder")
    assert is_lan_shareable_workbook(wb_path)
    assert not is_lan_shareable_workbook(tmp_path / "data.csv")
    assert is_network_path(r"\\192.168.1.50\KeToan\BaoCaoLAN.xlsx")
    assert not is_network_path(wb_path)
    assert canonical_path_key(wb_path) == canonical_path_key(str(wb_path))

    # Bind real listening TCP socket to simulate active Host A
    srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    srv.bind(("127.0.0.1", 0))
    srv.listen(4)
    port = int(srv.getsockname()[1])
    try:
        now = time.time()
        tok_a = generate_session_token()
        lock_a = LanHostLock(
            file_name=wb_path.name,
            canonical_path=canonical_path_key(wb_path),
            host_id="host-a",
            host_name="Nguyen Van A",
            machine_name="PC-KETOAN-01",
            lan_ips=["127.0.0.1"],
            urls=[f"ws://127.0.0.1:{port}/collab"],
            port=port,
            tls=False,
            session_token=tok_a,
            created_ts=now,
            heartbeat_ts=now,
        )
        ok_a, owner_a = claim_sidecar_lock(wb_path, lock_a)
        assert ok_a and owner_a is not None and owner_a.host_id == "host-a"
        assert sidecar_lock_path(wb_path).is_file()

        # Host B cannot steal live Host A's lock
        lock_b = LanHostLock(
            file_name=wb_path.name,
            canonical_path=canonical_path_key(wb_path),
            host_id="host-b",
            host_name="Tran Thi B",
            machine_name="PC-KETOAN-02",
            lan_ips=["127.0.0.1"],
            urls=[f"ws://127.0.0.1:{_unused_tcp_port()}/collab"],
            port=port + 1,
            tls=False,
            session_token="other",
            created_ts=now,
            heartbeat_ts=now,
        )
        ok_b, cur_owner = claim_sidecar_lock(wb_path, lock_b)
        assert not ok_b and cur_owner is not None and cur_owner.host_id == "host-a"

        # Wrong host_id cannot release or refresh Host A's lock
        assert not refresh_sidecar_heartbeat(wb_path, "host-b", peer_count=9)
        assert not release_sidecar_lock(wb_path, "host-b")
        assert refresh_sidecar_heartbeat(wb_path, "host-a", peer_count=3, saved_rev=5)
        reloaded = read_sidecar_lock(wb_path)
        assert reloaded is not None and reloaded.peer_count == 3 and reloaded.saved_rev == 5
    finally:
        srv.close()

    # After Host A socket dies (ConnectionRefusedError), Host B can immediately take over < 1s
    assert not is_lock_alive(read_sidecar_lock(wb_path), probe_port=True)  # type: ignore[arg-type]
    # Stale timestamp without socket probe also reports dead after TTL
    stale = read_sidecar_lock(wb_path)
    assert stale is not None
    assert not is_lock_alive(stale, now=stale.heartbeat_ts + LOCK_HEARTBEAT_TTL_SEC + 1.0, probe_port=False)

    srv_b = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    srv_b.bind(("127.0.0.1", 0))
    srv_b.listen(4)
    port_b = int(srv_b.getsockname()[1])
    try:
        lock_b.port = port_b
        lock_b.urls = [f"ws://127.0.0.1:{port_b}/collab"]
        ok_takeover, cur_b = claim_sidecar_lock(wb_path, lock_b)
        assert ok_takeover and cur_b is not None and cur_b.host_id == "host-b"
        assert release_sidecar_lock(wb_path, "host-b")
        assert not sidecar_lock_path(wb_path).exists()
    finally:
        srv_b.close()

    # LAN IP detection returns non-loopback valid IPv4s (if interface available)
    ips = detect_lan_ipv4_addresses()
    assert all(not ip.startswith("127.") for ip in ips)

    # UDP Beacon advertises sanitized metadata ONLY (never session_token or cell values)
    beacon = LanDiscoveryBeacon(
        lambda: {
            "session_id": "sess-123",
            "file_name": "BaoCaoLAN.xlsx",
            "host_name": "Alice",
            "machine_name": "PC-01",
            "url": "ws://127.0.0.1:45555/collab",
            "tls": True,
            "require_approval": True,
            "requires_token": False,
            "session_token": "SECRET_DO_NOT_LEAK",
            "peer_count": 2,
        },
        discovery_port=0,
        bind_ip="127.0.0.1",
    )
    bport = beacon.start()
    assert bport > 0
    try:
        found = scan_lan_sessions(timeout=0.35, discovery_port=bport, target_hosts=("127.0.0.1",))
        assert len(found) == 1
        assert found[0]["file_name"] == "BaoCaoLAN.xlsx"
        assert found[0]["peer_count"] == 2
        assert "SECRET_DO_NOT_LEAK" not in json.dumps(found)
    finally:
        beacon.stop()


def test_bridge_read_only_guards_bytes_roundtrip_and_atomic_save(qapp, tmp_path: Path) -> None:
    src = WorkbookBridge()
    src.set_cell_input(0, 0, "Total")
    src.set_cell_input(0, 1, "=10+25")
    src.apply_style_range(0, 0, 0, 1, {"font": {"bold": True}, "fill": {"pattern": "solid", "fg_rgb": 0xE2EFDA}})
    src.merge_cells(1, 0, 1, 1)
    src.set_col_width(0, 24.0)
    src.set_comment(0, 0, "Note A", author="Alice")
    src.set_cell_hyperlink(0, 1, "https://example.org", display="Ref")

    target = tmp_path / "SharedCopy.xlsx"
    src.save_file_atomic(target, password="Secret!1")
    assert target.is_file()
    assert not src.is_dirty
    assert src.current_file_path == str(target)

    raw_bytes = src.save_xlsx_bytes(password=None)

    dst = WorkbookBridge()
    dst.set_selection((0, 1), [(0, 1, 0, 1)])
    dst.set_read_only(True, "Read-Only by Host PC-01")
    dst.load_workbook_bytes(
        raw_bytes,
        file_path=str(target),
        encryption_password="Secret!1",
        preserve_view_state=True,
        reset_read_only=False,
    )
    assert dst.is_read_only
    assert dst.active_cell() == (0, 1)
    assert dst.get_cell_value(0, 1) == 35.0
    assert dst.get_cell_style(0, 0)["font"]["bold"] is True
    assert dst.merged_ranges() == [(1, 0, 1, 1)]
    assert dst.get_col_width(0) == pytest.approx(24.0)
    assert dst.get_cell_comment(0, 0) == "Note A"
    assert dst.get_cell_hyperlink(0, 1) == "https://example.org"
    assert not dst.is_cell_editable(0, 0)

    # Interactive mutations must be blocked while Read-Only
    with pytest.raises(ValueError, match="Read-Only"):
        dst.set_cell_input(2, 0, "Blocked")
    with pytest.raises(ValueError, match="Read-Only"):
        dst.apply_style_range(0, 0, 0, 0, {"font": {"italic": True}})
    with pytest.raises(ValueError, match="Read-Only"):
        dst.add_sheet("NewSheet")
    with pytest.raises(ValueError, match="Read-Only"):
        dst.set_col_width(1, 30.0)
    assert dst.get_cell_raw_input(2, 0) is None

    # Internal remote sync bypass succeeds cleanly
    with dst.bypass_read_only():
        dst.set_cell_input(2, 0, "SyncedFromHost")
    assert dst.get_cell_raw_input(2, 0) == "SyncedFromHost"

    # Preserved encryption password keeps file encrypted when promoted Guest saves atomically
    dst.set_read_only(False)
    dst.save_file_atomic(target)
    reopened = WorkbookBridge()
    with pytest.raises(ValueError):
        reopened.open_file(target)
    reopened.open_file(target, password="Secret!1")
    assert reopened.get_cell_raw_input(2, 0) == "SyncedFromHost"


def test_hub_approval_security_full_xlsx_sync_deltas_resync_and_save(qtbot, tmp_path: Path) -> None:
    from hms_excel.collab import CoAuthorClient, CoAuthorController, scan_lan_sessions

    wb_path = tmp_path / "TeamBudget.xlsx"
    host_bridge = WorkbookBridge()
    host_bridge.set_cell_input(0, 0, "Header")
    host_bridge.set_cell_input(0, 1, "=10+5")
    host_bridge.apply_style_range(0, 0, 0, 0, {"font": {"bold": True, "color_rgb": 0x107C10}})
    host_bridge.save_file_atomic(wb_path)

    host_ctrl = CoAuthorController(host_bridge)
    guest_bridge = WorkbookBridge()
    guest_ctrl = CoAuthorController(guest_bridge)
    rejected_ctrl = CoAuthorController(WorkbookBridge())

    try:
        # 1. Start LAN File Host with require_approval=True + TLS + ephemeral UDP discovery
        url = host_ctrl.start_lan_file_host(
            wb_path,
            display_name="MayChu-A",
            tls=True,
            require_approval=True,
            udp_announce=True,
            udp_discovery_port=0,
        )
        assert url.startswith("wss://")
        assert host_ctrl.hub is not None
        assert host_ctrl.hub.beacon_port > 0
        lock = read_sidecar_lock(wb_path)
        assert lock is not None and lock.host_name == "MayChu-A" and lock.require_approval

        # UDP LAN scanner discovers host without leaking session_token
        found = scan_lan_sessions(
            timeout=0.35,
            discovery_port=host_ctrl.hub.beacon_port,
            target_hosts=("127.0.0.1",),
        )
        assert len(found) == 1
        assert found[0]["file_name"] == "TeamBudget.xlsx"
        assert lock.session_token not in json.dumps(found)

        # 2. Unapproved raw socket client MUST NOT receive snapshot and CANNOT mutate Hub state
        rogue = CoAuthorClient(host_ctrl.hub.local_url, display_name="Rogue", machine_name="ROGUE-PC")
        rogue.connect(session_token="wrong_token", request_approval=True)
        try:
            rogue.send_json(
                {
                    "type": "cell_edit",
                    "op_id": "rogue1",
                    "base_rev": 0,
                    "sheet": "Sheet1",
                    "row": 0,
                    "col": 0,
                    "input": "HACKED",
                }
            )
            qtbot.waitUntil(
                lambda: host_ctrl.pump_messages() >= 0 and len(host_ctrl.pending_access_requests) == 1,
                timeout=3000,
            )
            frames = []
            deadline = time.monotonic() + 0.5
            while time.monotonic() < deadline:
                while not rogue.inbound.empty():
                    frames.append(rogue.inbound.get_nowait())
                time.sleep(0.02)
            assert not any(f.get("type") in ("snapshot", "snapshot_xlsx") for f in frames)
            assert any(f.get("type") == "access_denied" for f in frames)
            assert host_bridge.get_cell_raw_input(0, 0) == "Header"

            # Host rejects rogue -> receives access_decision=readonly
            req_rogue = host_ctrl.pending_access_requests[0]
            assert req_rogue.via_udp is True
            assert host_ctrl.respond_access_request(req_rogue.peer_id, "readonly")
            qtbot.waitUntil(
                lambda: (
                    not rogue.inbound.empty()
                    and rogue.inbound.get_nowait().get("decision") == "readonly"
                )
                or any(f.get("decision") == "readonly" for f in frames),
                timeout=3000,
            )
        finally:
            rogue.close()

        # 3. Legitimate Guest joins via sidecar session_token requesting Co-Edit -> waits pending -> Host approves
        guest_bridge.set_read_only(True, "Pending approval")
        guest_ctrl.join_session(
            host_ctrl.hub.local_url,
            display_name="MayKhach-B",
            session_token=lock.session_token,
            request_approval=True,
            shared_file_path=wb_path,
            host_name="MayChu-A",
        )
        qtbot.waitUntil(
            lambda: (
                host_ctrl.pump_messages() >= 0
                and guest_ctrl.pump_messages() >= 0
                and len(host_ctrl.pending_access_requests) == 1
                and guest_ctrl.is_pending_approval
            ),
            timeout=3000,
        )
        req_b = host_ctrl.pending_access_requests[0]
        assert req_b.has_share_token is True and not req_b.via_udp
        decisions: list[str] = []
        guest_ctrl.access_decision_received.connect(lambda d, _r: decisions.append(d))
        assert host_ctrl.respond_access_request(req_b.peer_id, "approve", remember_machine=True)
        qtbot.waitUntil(
            lambda: (
                host_ctrl.pump_messages() >= 0
                and guest_ctrl.pump_messages() >= 0
                and guest_ctrl.is_approved
                and decisions == ["approve"]
                and guest_bridge.get_cell_value(0, 1) == 15.0
                and guest_bridge.get_cell_style(0, 0)["font"]["bold"] is True
            ),
            timeout=4000,
        )
        guest_bridge.set_read_only(False)

        # 4. Live Formatting, Merge, Column Width, Row Height, Comment & Hyperlink replication
        host_bridge.apply_style_range(1, 0, 1, 1, {"fill": {"pattern": "solid", "fg_rgb": 0xFFF2CC}})
        host_bridge.merge_cells(2, 0, 2, 2)
        host_bridge.set_col_width(0, 28.5)
        host_bridge.set_row_height(1, 32.0)
        host_bridge.set_comment(0, 0, "Checked LAN", author="MayChu-A")
        host_bridge.set_cell_hyperlink(0, 1, "https://hms.example.org", display="Doc")
        qtbot.waitUntil(
            lambda: (
                host_ctrl.pump_messages() >= 0
                and guest_ctrl.pump_messages() >= 0
                and guest_bridge.get_cell_style(1, 0)["fill"]["fg_rgb"] == 0xFFF2CC
                and (2, 0, 2, 2) in guest_bridge.merged_ranges()
                and guest_bridge.get_col_width(0) == pytest.approx(28.5)
                and guest_bridge.get_row_height(1) == pytest.approx(32.0)
                and guest_bridge.get_cell_comment(0, 0) == "Checked LAN"
                and guest_bridge.get_cell_hyperlink(0, 1) == "https://hms.example.org"
            ),
            timeout=4000,
        )

        # 5. Structural mutation (insert_rows) triggers debounced full_resync keeping shifts consistent
        guest_bridge.set_cell_input(3, 0, "BelowRow")
        qtbot.waitUntil(
            lambda: (
                host_ctrl.pump_messages() >= 0
                and guest_ctrl.pump_messages() >= 0
                and host_bridge.get_cell_raw_input(3, 0) == "BelowRow"
            ),
            timeout=4000,
        )
        host_bridge.insert_rows(1, 1)
        qtbot.waitUntil(
            lambda: (
                host_ctrl.pump_messages() >= 0
                and guest_ctrl.pump_messages() >= 0
                and guest_bridge.get_cell_raw_input(4, 0) == "BelowRow"
                and (3, 0, 3, 2) in guest_bridge.merged_ranges()
            ),
            timeout=4000,
        )

        # 6. Coordinated Guest Ctrl+S -> host_save_requested -> notify_host_saved -> guest save_committed
        assert guest_ctrl.is_guest_connected
        save_reqs: list[str] = []
        host_ctrl.host_save_requested.connect(lambda _pid, who: save_reqs.append(who))
        saved_notices: list[str] = []
        guest_ctrl.save_committed.connect(lambda by, _ts, _rev: saved_notices.append(by))

        assert guest_ctrl.request_remote_save() is True
        qtbot.waitUntil(
            lambda: host_ctrl.pump_messages() >= 0 and len(save_reqs) == 1,
            timeout=3000,
        )
        host_bridge.save_file_atomic(wb_path)
        host_ctrl.notify_host_saved(saved_by=save_reqs[0])
        qtbot.waitUntil(
            lambda: guest_ctrl.pump_messages() >= 0 and saved_notices == ["MayKhach-B"],
            timeout=3000,
        )
        assert not guest_bridge.is_dirty

        # Verify remembered machine auto-approves on reconnect with matching session_token
        guest_ctrl.disconnect_session()
        guest_ctrl.join_session(
            host_ctrl.hub.local_url,
            display_name="MayKhach-B",
            session_token=lock.session_token,
            request_approval=True,
        )
        qtbot.waitUntil(
            lambda: (
                host_ctrl.pump_messages() >= 0
                and guest_ctrl.pump_messages() >= 0
                and guest_ctrl.is_approved
                and len(host_ctrl.pending_access_requests) == 0
            ),
            timeout=3000,
        )

        # 7. Graceful Host close notifies Guest via host_closing_received
        closing_events: list[tuple[bool, str]] = []
        guest_ctrl.host_closing_received.connect(
            lambda saved, host: closing_events.append((saved, host))
        )
        host_ctrl.disconnect_session(announce_close=True, saved=True)
        qtbot.waitUntil(
            lambda: guest_ctrl.pump_messages() >= 0 and closing_events == [(True, "MayChu-A")],
            timeout=3000,
        )
        assert not sidecar_lock_path(wb_path).exists()
    finally:
        rejected_ctrl.disconnect_session()
        guest_ctrl.disconnect_session()
        host_ctrl.disconnect_session()
        assert not sidecar_lock_path(wb_path).exists()


def test_ui_two_window_lan_host_readonly_and_coedit_full_workflow(
    qtbot, tmp_path: Path
) -> None:
    from hms_excel.app import ExcelMainWindow

    wb_path = tmp_path / "SharedSales.xlsx"
    seed = WorkbookBridge()
    seed.set_cell_input(0, 0, "Init")
    seed.set_cell_input(0, 1, "=10+20")
    seed.save_file_atomic(wb_path)

    win1 = ExcelMainWindow()
    win2 = ExcelMainWindow()
    win3 = ExcelMainWindow()
    qtbot.addWidget(win1)
    qtbot.addWidget(win2)
    qtbot.addWidget(win3)

    is_shared_test_file = lambda p: Path(p).parent == tmp_path
    for w in (win1, win2, win3):
        w.set_lan_path_detector(is_shared_test_file)

    try:
        # 1. First PC opens network file -> automatically becomes LAN Host
        win1.open_file(wb_path)
        assert win1.collab_controller.is_hosting
        assert not win1.bridge.is_read_only
        assert not win1.lan_info_bar.isVisible()
        assert "Máy chủ" in win1.status_bar.lan_status_btn.text()
        assert sidecar_lock_path(wb_path).exists()
        win1.backstage.refresh()
        assert "Máy chủ LAN" in win1.backstage.info_lan_status_label.text()

        # Unsaved change on Host stays in memory until approved Guest syncs
        win1.bridge.set_cell_input(1, 0, "HostMemoryOnly")

        # 2. PC 2 opens same file & picks Choice 2 (Read-Only)
        open_prompts_w2: list[bool] = []

        def _pick_readonly(_p, lock, alive: bool) -> str:
            open_prompts_w2.append(alive)
            assert lock.file_name == "SharedSales.xlsx"
            return "read_only"

        win2.set_shared_open_handler(_pick_readonly)
        win2.open_file(wb_path)
        assert open_prompts_w2 == [True]
        assert not win2.collab_controller.is_connected
        assert win2.bridge.is_read_only
        assert "[Chỉ đọc]" in win2.windowTitle()
        assert win2.lan_info_bar.isVisibleTo(win2)
        assert win2.lan_request_coedit_btn.isVisibleTo(win2)
        assert win2.lan_reload_btn.isVisibleTo(win2)
        assert win2.lan_save_copy_btn.isVisibleTo(win2)
        assert win2.status_bar.lan_status_btn.text() == "LAN: Chỉ đọc"
        assert win2.grid_canvas._check_cell_editable(0, 0) is False
        assert "chỉ đọc" in win2.status_bar.notice_text().lower() or "máy chủ" in win2.status_bar.notice_text().lower()
        assert win2.trigger_autorecover_save(force=True) is None
        # Pending Host memory should NOT appear in Read-Only on-disk open
        assert win2.bridge.get_cell_value(1, 0) is None

        # Host saves update to disk -> Read-Only detects mtime bump & reloads cleanly
        win1.bridge.set_cell_input(0, 2, "OnDiskRev2")
        win1.save_file()
        assert not win1.bridge.is_dirty
        import os

        cur_stat = wb_path.stat()
        os.utime(wb_path, (cur_stat.st_atime, cur_stat.st_mtime + 2.0))
        win2._on_lan_watch_tick()
        qtbot.waitUntil(lambda: win2._lan_reload_available, timeout=3000)
        assert "Có bản mới" in win2.lan_reload_btn.text()
        win2.reload_shared_workbook()
        assert win2.bridge.is_read_only
        assert win2.bridge.get_cell_value(0, 2) == "OnDiskRev2"
        assert win2._lan_reload_available is False

        # Test Save Copy from Read-Only unlocks new independent local copy
        local_copy = tmp_path / "LocalCopy_Outside" / "MyCopy.xlsx"
        local_copy.parent.mkdir(parents=True, exist_ok=True)
        win2.save_file(local_copy)
        assert local_copy.exists()
        assert not win2.bridge.is_read_only

        # 3. PC 3 picks Choice 1 (Request Co-Edit) -> Host first denies, then approves
        decisions_given: list[str] = ["deny", "approve"]
        win1.set_access_approval_handler(
            lambda _pid, _name, _host: (decisions_given.pop(0), False)
        )
        win3.set_shared_open_handler(lambda _p, _lock, _alive: "request_coedit")
        win3.open_file(wb_path)
        qtbot.waitUntil(
            lambda: (
                win1.collab_controller.pump_messages() >= 0
                and win3.collab_controller.pump_messages() >= 0
                and not win3.collab_controller.is_connected
                and win3.bridge.is_read_only
            ),
            timeout=4000,
        )
        assert len(decisions_given) == 1

        # Re-request from info bar -> Host approves -> Guest unlocks & gets live memory snapshot!
        win3._request_coedit_from_info_bar()
        qtbot.waitUntil(
            lambda: (
                win1.collab_controller.pump_messages() >= 0
                and win3.collab_controller.pump_messages() >= 0
                and win3.collab_controller.is_approved
                and not win3.bridge.is_read_only
                and win3.bridge.get_cell_value(1, 0) == "HostMemoryOnly"
            ),
            timeout=4000,
        )
        assert "Cùng sửa" in win3.status_bar.lan_status_btn.text()
        assert "[Chỉ đọc]" not in win3.windowTitle()
        assert win3.trigger_autorecover_save(force=True) is None

        # Co-editing live changes from Guest -> Host + Guest coordinated Ctrl+S atomic save
        win3.bridge.set_cell_input(0, 3, "ByWin3")
        win3.bridge.apply_style_range(0, 3, 0, 3, {"font": {"bold": True}, "fill": {"pattern": "solid", "fg_rgb": 0xD9E1F2}})
        win3.bridge.set_col_width(3, 24.0)
        win3.bridge.merge_cells(2, 0, 2, 1)
        qtbot.waitUntil(
            lambda: (
                win1.collab_controller.pump_messages() >= 0
                and win3.collab_controller.pump_messages() >= 0
                and win1.bridge.get_cell_value(0, 3) == "ByWin3"
                and win1.bridge.get_cell_style(0, 3)["font"]["bold"] is True
                and win1.bridge.get_col_width(3) == pytest.approx(24.0)
                and (2, 0, 2, 1) in win1.bridge.merged_ranges()
            ),
            timeout=4000,
        )

        win3.save_file()
        qtbot.waitUntil(
            lambda: (
                win1.collab_controller.pump_messages() >= 0
                and win3.collab_controller.pump_messages() >= 0
                and not win3.bridge.is_dirty
            ),
            timeout=4000,
        )
        verify = WorkbookBridge()
        verify.load_workbook(wb_path, record_recent=False)
        assert verify.get_cell_value(0, 3) == "ByWin3"
        assert verify.get_cell_value(1, 0) == "HostMemoryOnly"
        assert verify.get_cell_style(0, 3)["fill"]["fg_rgb"] == 0xD9E1F2
        assert verify.get_col_width(3) == pytest.approx(24.0)
        assert (2, 0, 2, 1) in verify.merged_ranges()

        # 4. Graceful Host Close drops Guest cleanly to Read-Only & 1-click Takeover Host
        win1.close()
        qtbot.waitUntil(
            lambda: (
                win3.collab_controller.pump_messages() >= 0
                and win3.bridge.is_read_only
                and win3.lan_takeover_btn.isVisibleTo(win3)
            ),
            timeout=4000,
        )
        assert win3.takeover_lan_host() is True
        assert win3.collab_controller.is_hosting
        assert not win3.bridge.is_read_only
        win3.bridge.set_cell_input(3, 0, "AfterTakeover")
        win3.save_file()

        verify2 = WorkbookBridge()
        verify2.load_workbook(wb_path, record_recent=False)
        assert verify2.get_cell_value(3, 0) == "AfterTakeover"
    finally:
        for w in (win1, win2, win3):
            try:
                w.close()
            except RuntimeError:
                pass
        assert not sidecar_lock_path(wb_path).exists()


def test_ui_lan_dialogs_multi_cell_presence_paint_and_encrypted_failover(
    qtbot, tmp_path: Path
) -> None:
    from PySide6.QtGui import QImage, QPainter

    from hms_excel.app import ExcelMainWindow
    from hms_excel.ui.dialogs import (
        CoAuthorTrackChangesDialog,
        HostApprovalDialog,
        SharedLanOpenDialog,
    )
    from hms_excel_core import PyWorkbook

    # 1. SharedLanOpenDialog & HostApprovalDialog buttons
    dlg_open = SharedLanOpenDialog("TeamPlan.xlsx", host_name="PC-Host", peer_count=2, host_alive=True)
    qtbot.addWidget(dlg_open)
    dlg_open.request_coedit_btn.click()
    assert dlg_open.selected_choice() == "request_coedit"

    dlg_ro = SharedLanOpenDialog("TeamPlan.xlsx", host_name="PC-Host", peer_count=2, host_alive=True)
    qtbot.addWidget(dlg_ro)
    dlg_ro.read_only_btn.click()
    assert dlg_ro.selected_choice() == "read_only"

    dlg_dead = SharedLanOpenDialog("TeamPlan.xlsx", host_name="PC-Old", peer_count=1, host_alive=False)
    qtbot.addWidget(dlg_dead)
    dlg_dead.request_coedit_btn.click()
    assert dlg_dead.selected_choice() == "takeover_host"

    dlg_app = HostApprovalDialog(file_name="TeamPlan.xlsx", requester_name="LanGuest", requester_host="DESKTOP-9")
    qtbot.addWidget(dlg_app)
    dlg_app.remember_chk.setChecked(True)
    dlg_app.approve_btn.click()
    assert dlg_app.decision() == "approve"
    assert dlg_app.remember_machine() is True

    # 2. Multi-cell remote peer presence paint & CoAuthorTrackChangesDialog UDP scanner / requests UI
    win_host = ExcelMainWindow()
    win_guest = ExcelMainWindow()
    qtbot.addWidget(win_host)
    qtbot.addWidget(win_guest)
    try:
        win_host.grid_canvas.resize(640, 360)
        win_host.grid_canvas.set_remote_peers(
            [
                {
                    "peer_id": "p1",
                    "display_name": "GuestMulti",
                    "color": "#107C10",
                    "sheet": "Sheet1",
                    "r0": 0,
                    "c0": 0,
                    "r1": 2,
                    "c1": 2,
                }
            ]
        )
        img = QImage(640, 360, QImage.Format.Format_ARGB32_Premultiplied)
        img.fill(0xFFFFFFFF)
        painter = QPainter(img)
        all_rows = [(r, 24.0 + r * 20.0, 20.0) for r in range(5)]
        all_cols = [(c, 48.0 + c * 64.0, 64.0) for c in range(5)]
        win_host.grid_canvas._paint_remote_peers(painter, all_rows, all_cols, 48, 24, img.rect())
        painter.end()
        # Pixel along bottom border of spanning range A1:C3 (c=2 right edge / r=2 bottom edge) must be tinted/colored
        px_tint = img.pixelColor(180, 75)
        assert px_tint.rgb() != 0xFFFFFFFF

        # CoAuthorTrackChangesDialog LAN share toggle + scanner + approval buttons
        dlg_h = CoAuthorTrackChangesDialog(win_host.bridge, win_host.collab_controller)
        qtbot.addWidget(dlg_h)
        dlg_h.lan_share_chk.setChecked(True)
        assert dlg_h.host_edit.text() == "0.0.0.0"
        assert dlg_h.tls_chk.isChecked()
        assert dlg_h.require_approval_chk.isChecked()
        dlg_h._on_host()
        assert win_host.collab_controller.is_hosting
        assert dlg_h.lan_urls_edit.text()

        beacon_port = win_host.collab_controller.hub.beacon_port
        assert beacon_port > 0
        dlg_g = CoAuthorTrackChangesDialog(win_guest.bridge, win_guest.collab_controller)
        qtbot.addWidget(dlg_g)
        dlg_g.set_lan_scanner(
            lambda timeout=0.35, discovery_port=0: scan_lan_sessions(
                timeout=timeout,
                discovery_port=beacon_port,
                target_hosts=("127.0.0.1",),
            ),
            discovery_port=beacon_port,
        )
        found = dlg_g.scan_lan_sessions_ui()
        assert len(found) == 1
        assert dlg_g.lan_sessions_table.rowCount() == 1
        dlg_g.lan_sessions_table.selectRow(0)
        dlg_g._on_join_scanned()

        qtbot.waitUntil(
            lambda: (
                win_host.collab_controller.pump_messages() >= 0
                and len(win_host.collab_controller.pending_access_requests) == 1
            ),
            timeout=4000,
        )
        dlg_h.refresh()
        assert dlg_h.pending_requests_table.rowCount() == 1
        dlg_h.pending_requests_table.selectRow(0)
        dlg_h.approve_req_btn.click()
        qtbot.waitUntil(
            lambda: (
                win_host.collab_controller.pump_messages() >= 0
                and win_guest.collab_controller.pump_messages() >= 0
                and win_guest.collab_controller.is_approved
            ),
            timeout=4000,
        )
    finally:
        win_guest.close()
        win_host.close()

    # 3. Password-protected encrypted .xlsx LAN sharing & Host failover retains password
    enc_path = tmp_path / "SecretLan.xlsx"
    enc_seed = WorkbookBridge()
    enc_seed.set_cell_input(0, 0, "SecretHeader")
    enc_seed.save_file_atomic(enc_path, password="hms-secret-2026")

    ew1 = ExcelMainWindow()
    ew2 = ExcelMainWindow()
    qtbot.addWidget(ew1)
    qtbot.addWidget(ew2)
    for w in (ew1, ew2):
        w.set_lan_path_detector(lambda p: Path(p).parent == tmp_path)
    try:
        ew1.open_file(enc_path, password="hms-secret-2026")
        assert ew1.collab_controller.is_hosting
        ew1.set_access_approval_handler(lambda _p, _n, _h: ("approve", False))
        ew2.set_shared_open_handler(lambda _p, _l, _a: "request_coedit")
        ew2.open_file(enc_path, password="hms-secret-2026")
        qtbot.waitUntil(
            lambda: (
                ew1.collab_controller.pump_messages() >= 0
                and ew2.collab_controller.pump_messages() >= 0
                and ew2.collab_controller.is_approved
                and not ew2.bridge.is_read_only
            ),
            timeout=4000,
        )
        ew2.bridge.set_cell_input(0, 1, "EncryptedCoEdit")
        ew1.close()
        qtbot.waitUntil(
            lambda: (
                ew2.collab_controller.pump_messages() >= 0
                and ew2.bridge.is_read_only
                and ew2.lan_takeover_btn.isVisibleTo(ew2)
            ),
            timeout=4000,
        )
        assert ew2.takeover_lan_host() is True
        ew2.save_file()

        with pytest.raises(Exception):
            WorkbookBridge().open_file(enc_path)
        wb_ok = WorkbookBridge()
        wb_ok.open_file(enc_path, password="hms-secret-2026")
        assert wb_ok.get_cell_value(0, 1) == "EncryptedCoEdit"
    finally:
        for w in (ew1, ew2):
            try:
                w.close()
            except RuntimeError:
                pass
        assert not sidecar_lock_path(enc_path).exists()


def test_review_regressions_lock_race_security_and_stale_reconnect(
    qtbot, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Cover stale takeover race, hidden lock overwrite, virtual-NIC timeout, TLS pin & stale auto_ok."""
    import ctypes
    import threading
    from unittest.mock import patch

    from hms_excel.collab.lan_share import write_atomic_json
    from hms_excel.collab.sync_server import CoAuthorController

    # 1. Windows HIDDEN file attribute + atomic overwrite (no WinError 5)
    wb_path = tmp_path / "HiddenRace.xlsx"
    wb_seed = WorkbookBridge()
    wb_seed.set_cell_input(0, 0, "Seed")
    wb_seed.save_file_atomic(wb_path)
    lock_p = sidecar_lock_path(wb_path)
    write_atomic_json(lock_p, {"host_id": "dead-host", "heartbeat_ts": 1.0, "port": _unused_tcp_port()})
    if hasattr(ctypes, "windll"):
        ctypes.windll.kernel32.SetFileAttributesW(str(lock_p), 0x02)
    write_atomic_json(lock_p, {"host_id": "dead-host-2", "heartbeat_ts": 1.0, "port": _unused_tcp_port(), "lan_ips": ["127.0.0.1"], "urls": []})

    # 2. Virtual NIC timeout must NOT mask explicit ConnectionRefusedError on primary endpoint
    dead_port = _unused_tcp_port()
    now = time.time()
    refused_plus_timeout_lock = LanHostLock(
        file_name=wb_path.name,
        canonical_path=canonical_path_key(wb_path),
        host_id="dead-vpn",
        host_name="DeadVPN",
        machine_name="PC-DEAD",
        lan_ips=["127.0.0.1", "198.51.100.99"],
        urls=[f"wss://127.0.0.1:{dead_port}/collab", f"wss://198.51.100.99:{dead_port}/collab"],
        port=dead_port,
        tls=True,
        session_token="tok",
        created_ts=now,
        heartbeat_ts=now,
    )

    def _mock_create_conn(addr, timeout=0.6):
        if addr[0] == "127.0.0.1":
            raise ConnectionRefusedError("refused")
        raise TimeoutError("virtual adapter timeout")

    with patch(
        "hms_excel.collab.lan_share.socket.create_connection",
        side_effect=_mock_create_conn,
    ):
        assert is_lock_alive(refused_plus_timeout_lock) is False

    # Windows may need about 2 s to report a refused connection; a shorter probe sees a timeout
    def _slow_refusal(addr, timeout=0.6):
        if addr[0] == "127.0.0.1" and timeout > 2.1:
            raise ConnectionRefusedError("refused")
        raise TimeoutError("timed out before the refusal was reported")

    with patch(
        "hms_excel.collab.lan_share.socket.create_connection",
        side_effect=_slow_refusal,
    ):
        assert is_lock_alive(refused_plus_timeout_lock) is False

    # 3. Concurrent stale lock takeover -> exactly ONE winner
    srv_a = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    srv_b = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    srv_a.bind(("127.0.0.1", 0))
    srv_b.bind(("127.0.0.1", 0))
    srv_a.listen(2)
    srv_b.listen(2)
    port_a = int(srv_a.getsockname()[1])
    port_b = int(srv_b.getsockname()[1])
    try:
        barrier = threading.Barrier(2)
        results: list[tuple[bool, str]] = []
        res_lock = threading.Lock()

        def _racer(hid: str, port: int) -> None:
            cand = LanHostLock(
                file_name=wb_path.name,
                canonical_path=canonical_path_key(wb_path),
                host_id=hid,
                host_name=hid,
                machine_name=hid,
                lan_ips=["127.0.0.1"],
                urls=[f"ws://127.0.0.1:{port}/collab"],
                port=port,
                tls=False,
                session_token=f"tok-{hid}",
                created_ts=time.time(),
                heartbeat_ts=time.time(),
            )
            barrier.wait(timeout=3.0)
            ok, owner = claim_sidecar_lock(wb_path, cand)
            with res_lock:
                results.append((ok, owner.host_id if owner else ""))

        t1 = threading.Thread(target=_racer, args=("host-1", port_a))
        t2 = threading.Thread(target=_racer, args=("host-2", port_b))
        t1.start()
        t2.start()
        t1.join(timeout=5.0)
        t2.join(timeout=5.0)
        assert len(results) == 2
        winners = [r for r in results if r[0]]
        losers = [r for r in results if not r[0]]
        assert len(winners) == 1 and len(losers) == 1
        assert winners[0][1] == losers[0][1]
    finally:
        srv_a.close()
        srv_b.close()
        if lock_p.exists():
            release_sidecar_lock(wb_path, results[0][1])

    # 4. Stale bytes fix on remembered reconnect (auto_ok), TLS SHA-256 mismatch & reconnect_token binding
    b_host = WorkbookBridge()
    b_host.open_file(wb_path)
    b_host.set_cell_input(0, 0, "HostInitV1")
    ctrl_h = CoAuthorController(b_host)
    b_g1 = WorkbookBridge()
    ctrl_g1 = CoAuthorController(b_g1)
    b_spoof = WorkbookBridge()
    ctrl_spoof = CoAuthorController(b_spoof)
    try:
        ctrl_h.start_host(
            host="127.0.0.1",
            port=0,
            display_name="HostSec",
            tls=True,
            require_approval=True,
            session_token="sec-tok-1",
        )
        assert len(ctrl_h.hub.cert_sha256) == 64

        # Wrong TLS certificate fingerprint MUST fail before sending token
        with pytest.raises(ValueError, match="TLS"):
            ctrl_g1.join_session(
                ctrl_h.session_url,
                display_name="Guest1",
                tls_cert_sha256="0" * 64,
                session_token="sec-tok-1",
                request_approval=True,
            )

        # Correct fingerprint joins and gets remembered
        ctrl_g1.join_session(
            ctrl_h.session_url,
            display_name="Guest1",
            tls_cert_sha256=ctrl_h.hub.cert_sha256,
            session_token="sec-tok-1",
            request_approval=True,
        )
        qtbot.waitUntil(
            lambda: (
                ctrl_h.pump_messages() >= 0
                and len(ctrl_h.pending_access_requests) == 1
            ),
            timeout=4000,
        )
        pid = ctrl_h.pending_access_requests[0].peer_id
        ctrl_h.respond_access_request(pid, "approve", remember_machine=True)
        qtbot.waitUntil(
            lambda: ctrl_g1.pump_messages() >= 0 and ctrl_g1.is_approved,
            timeout=4000,
        )
        assert b_g1.get_cell_value(0, 0) == "HostInitV1"

        # Disconnect Guest 1, modify Host heavily (must invalidate stale hub snapshot bytes!)
        ctrl_g1.disconnect_session()
        b_host.set_cell_input(0, 0, "HostEditedV2_Fresh")
        b_host.set_cell_input(1, 0, "FreshRow2")

        # Spoofed peer with SAME machine_name/IP but wrong reconnect_token MUST NOT auto-approve!
        ctrl_spoof.join_session(
            ctrl_h.session_url,
            display_name="Spoofer",
            tls_cert_sha256=ctrl_h.hub.cert_sha256,
            session_token="sec-tok-1",
            reconnect_token="wrong-token",
            request_approval=True,
        )
        qtbot.waitUntil(
            lambda: (
                ctrl_h.pump_messages() >= 0
                and ctrl_spoof.pump_messages() >= 0
                and len(ctrl_h.pending_access_requests) == 1
            ),
            timeout=4000,
        )
        ctrl_spoof.disconnect_session()

        # Genuine Guest 1 reconnects automatically using remembered reconnect_token -> receives FRESH bytes!
        ctrl_g1.join_session(
            ctrl_h.session_url,
            display_name="Guest1",
            tls_cert_sha256=ctrl_h.hub.cert_sha256,
            session_token="sec-tok-1",
            request_approval=True,
        )
        qtbot.waitUntil(
            lambda: (
                ctrl_h.pump_messages() >= 0
                and ctrl_g1.pump_messages() >= 0
                and ctrl_g1.is_approved
                and b_g1.get_cell_value(0, 0) == "HostEditedV2_Fresh"
            ),
            timeout=5000,
        )
        assert b_g1.get_cell_value(1, 0) == "FreshRow2"
    finally:
        ctrl_spoof.disconnect_session()
        ctrl_g1.disconnect_session()
        ctrl_h.disconnect_session()


def test_review_regressions_ui_guards_undo_scroll_and_multiwindow(
    qtbot, tmp_path: Path
) -> None:
    """Cover readonly decision, dropped-Guest save block, Save-As lock block, Undo/Redo, comments, scroll, multi-window."""
    from PySide6.QtGui import QImage, QPainter
    from PySide6.QtWidgets import QLabel

    from hms_excel.app import ExcelMainWindow
    from hms_excel.ui.dialogs import HostApprovalDialog

    wb_path = tmp_path / "TeamWork.xlsx"
    other_path = tmp_path / "OtherHosted.xlsx"
    for p, val in ((wb_path, "StartTeam"), (other_path, "OtherOwner")):
        s = WorkbookBridge()
        s.set_cell_input(0, 0, val)
        s.save_file_atomic(p)

    # Read-Only centralized mutator coverage + RTL remote peer painting
    ro_bridge = WorkbookBridge()
    ro_bridge.set_read_only(True, "Read-Only locked")
    for fn in (
        lambda: ro_bridge.replace_all("a", "b"),
        lambda: ro_bridge.delete_drawing("missing"),
        lambda: ro_bridge.set_encryption_password("secret"),
        lambda: ro_bridge.set_cell_protection(0, 0, 0, 0, locked=False),
        lambda: ro_bridge.toggle_auto_filter(),
        lambda: ro_bridge.drill_down_pivot_cell(0, 0),
        lambda: ro_bridge.set_r1c1_mode(True),
        lambda: ro_bridge.set_freeze_panes(1, 0),
        lambda: ro_bridge.set_split_panes(2, 2),
        lambda: ro_bridge.set_window_view(show_gridlines=False),
        lambda: ro_bridge.show_custom_view("Missing"),
    ):
        with pytest.raises(ValueError, match="Read-Only"):
            fn()
    assert not ro_bridge.is_dirty

    # HostApprovalDialog "readonly" decision
    dlg_ro = HostApprovalDialog(
        file_name="TeamWork.xlsx",
        requester_name="LanUser",
        requester_host="PC-2",
        requester_ip="192.168.1.25",
        via_udp=True,
        has_share_token=True,
    )
    qtbot.addWidget(dlg_ro)
    assert any("192.168.1.25" in lbl.text() for lbl in dlg_ro.findChildren(QLabel))
    dlg_ro.read_only_btn.click()
    assert dlg_ro.decision() == "readonly"

    win_host = ExcelMainWindow()
    win_other = ExcelMainWindow()
    win_guest = ExcelMainWindow()
    win_host_sib = None
    qtbot.addWidget(win_host)
    qtbot.addWidget(win_other)
    qtbot.addWidget(win_guest)
    for w in (win_host, win_other, win_guest):
        w.set_lan_path_detector(lambda p: Path(p).parent == tmp_path)

    try:
        win_host.open_file(wb_path)
        win_other.open_file(other_path)
        assert win_host.collab_controller.is_hosting
        assert win_other.collab_controller.is_hosting

        # Reversed (RTL selection) bounds (r0 > r1, c0 > c1), full column MAX_ROWS speed, & RTL sheet clip
        from hms_excel_core import MAX_ROWS

        win_host.grid_canvas.resize(640, 360)
        win_host.grid_canvas.set_remote_peers(
            [
                {
                    "peer_id": "rtl",
                    "display_name": "GuestRTL",
                    "color": "#107C10",
                    "sheet": "Sheet1",
                    "r0": 2,
                    "c0": 2,
                    "r1": 0,
                    "c1": 0,
                }
            ]
        )
        img = QImage(640, 360, QImage.Format.Format_ARGB32_Premultiplied)
        img.fill(0xFFFFFFFF)
        painter = QPainter(img)
        all_rows = [(r, 24.0 + r * 20.0, 20.0) for r in range(5)]
        all_cols = [(c, 48.0 + c * 64.0, 64.0) for c in range(5)]
        win_host.grid_canvas._paint_remote_peers(painter, all_rows, all_cols, 48, 24, img.rect())
        painter.end()
        # Both top-left (0,0) and bottom-right (2,2) must be tinted (did not collapse to (2,2))
        assert img.pixelColor(60, 42).rgb() != 0xFFFFFFFF
        assert img.pixelColor(180, 75).rgb() != 0xFFFFFFFF

        # Full column selection (0..MAX_ROWS-1) must paint fast & RTL sheet uses right_to_left grid bounds
        win_host.grid_canvas.set_remote_peers(
            [
                {
                    "peer_id": "fullcol",
                    "display_name": "FullCol",
                    "color": "#107C10",
                    "sheet": "Sheet1",
                    "r0": 0,
                    "c0": 0,
                    "r1": MAX_ROWS - 1,
                    "c1": 0,
                }
            ]
        )
        t_start = time.monotonic()
        win_host.bridge.set_right_to_left(True)
        win_host.grid_canvas._right_to_left = True
        img_rtl = QImage(640, 360, QImage.Format.Format_ARGB32_Premultiplied)
        img_rtl.fill(0xFFFFFFFF)
        rtl_cols = [(0, 520.0, 64.0)]
        p_rtl = QPainter(img_rtl)
        win_host.grid_canvas._paint_remote_peers(p_rtl, all_rows, rtl_cols, 48, 24, img_rtl.rect())
        p_rtl.end()
        assert (time.monotonic() - t_start) < 0.2
        assert img_rtl.pixelColor(550, 50).rgb() != 0xFFFFFFFF
        win_host.grid_canvas._right_to_left = False
        win_host.bridge.set_right_to_left(False)

        # open_new_window shares collab_controller & keeps host alive when win_host closes first!
        win_host_sib = win_host.open_new_window()
        qtbot.addWidget(win_host_sib)
        assert win_host_sib.collab_controller is win_host.collab_controller

        # Guest first receives "readonly", then "approve"
        decisions = [("readonly", False), ("approve", False)]
        win_host.set_access_approval_handler(lambda _p, _n, _h: decisions.pop(0))
        win_guest.set_shared_open_handler(lambda _p, _l, _a: "request_coedit")
        win_guest.open_file(wb_path)
        qtbot.waitUntil(
            lambda: (
                win_host.collab_controller.pump_messages() >= 0
                and win_guest.collab_controller.pump_messages() >= 0
                and not win_guest.collab_controller.is_connected
                and win_guest.bridge.is_read_only
            ),
            timeout=4000,
        )
        assert "chỉ đọc" in (win_guest.bridge.read_only_reason or "").lower()
        # UI Ribbon & GridCanvas Read-Only handlers must show status notice cleanly without uncaught ValueError
        from unittest.mock import patch as _patch
        from PySide6.QtCore import QEvent, QPointF, Qt
        from PySide6.QtGui import QMouseEvent

        win_guest._cmd_toggle_track_changes()
        win_guest._set_gridlines_visible(False)
        win_guest._cmd_delete_comment()

        rel_ev = QMouseEvent(
            QEvent.Type.MouseButtonRelease,
            QPointF(100.0, 100.0),
            QPointF(100.0, 100.0),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
        )
        win_guest.grid_canvas._drag_mode = "pl_margin"
        win_guest.grid_canvas._page_layout_margin_drag = ("left", 1.25, 10.0)
        win_guest.grid_canvas.mouseReleaseEvent(rel_ev)

        win_guest.grid_canvas._drag_mode = "split_h"
        win_guest.grid_canvas._split_drag_preview = (2, 2)
        win_guest.grid_canvas.mouseReleaseEvent(rel_ev)

        dbl_ev = QMouseEvent(
            QEvent.Type.MouseButtonDblClick,
            QPointF(100.0, 100.0),
            QPointF(100.0, 100.0),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
        for fake_hit in (
            ("split_both", 0, 0),
            ("col_resize", 0, 0),
            ("row_resize", 0, 0),
            ("pivot_expand", 0, 0),
        ):
            with (
                _patch.object(win_guest.grid_canvas, "_hit_test", return_value=fake_hit),
                _patch.object(
                    win_guest.grid_canvas,
                    "_pivot_expand_button_map",
                    return_value={(0, 0): {"pivot_id": 1, "field_name": "F", "item_label": "X", "collapsed": True}},
                ),
            ):
                win_guest.grid_canvas.mouseDoubleClickEvent(dbl_ev)
        assert win_guest.status_bar.notice_text()
        assert not win_guest.bridge.is_dirty

        win_guest._request_coedit_from_info_bar()
        qtbot.waitUntil(
            lambda: (
                win_host.collab_controller.pump_messages() >= 0
                and win_guest.collab_controller.pump_messages() >= 0
                and win_guest.collab_controller.is_approved
                and not win_guest.bridge.is_read_only
            ),
            timeout=4000,
        )

        # Save As from Guest onto OTHER active Host file must block BEFORE overwriting disk!
        with pytest.raises(ValueError, match="Máy chủ"):
            win_guest.save_file(other_path)
        chk_other = WorkbookBridge()
        chk_other.load_workbook(other_path, record_recent=False)
        assert chk_other.get_cell_value(0, 0) == "OtherOwner"

        # Undo/Redo formatting & merge sync across LAN + concurrent comments & hyperlinks + scroll preserve
        win_guest.grid_canvas._top_row = 12
        win_guest.grid_canvas._left_col = 4
        win_guest.bridge.set_cell_input(0, 1, "UndoMe")
        win_guest.bridge.set_col_width(1, 22.0)
        qtbot.waitUntil(
            lambda: (
                win_host.collab_controller.pump_messages() >= 0
                and win_guest.collab_controller.pump_messages() >= 0
                and win_host.bridge.get_cell_value(0, 1) == "UndoMe"
                and win_host.bridge.get_col_width(1) == pytest.approx(22.0)
            ),
            timeout=4000,
        )
        win_guest.bridge.undo()
        qtbot.waitUntil(
            lambda: (
                win_host.collab_controller.pump_messages() >= 0
                and win_guest.collab_controller.pump_messages() >= 0
                and win_host.bridge.get_col_width(1) != pytest.approx(22.0)
            ),
            timeout=4000,
        )
        win_guest.bridge.redo()
        qtbot.waitUntil(
            lambda: (
                win_host.collab_controller.pump_messages() >= 0
                and win_guest.collab_controller.pump_messages() >= 0
                and win_host.bridge.get_col_width(1) == pytest.approx(22.0)
            ),
            timeout=4000,
        )

        # Concurrent comments on different cells + scroll preservation on resync
        win_host.bridge.set_comment(5, 0, "HostNote")
        win_guest.bridge.set_comment(6, 0, "GuestNote")
        win_host.bridge.set_cell_hyperlink(7, 0, "https://hms.example/a")
        win_guest.bridge.set_cell_hyperlink(8, 0, "https://hms.example/b")
        qtbot.waitUntil(
            lambda: (
                win_host.collab_controller.pump_messages() >= 0
                and win_guest.collab_controller.pump_messages() >= 0
                and win_host.bridge.get_cell_comment(6, 0) is not None
                and win_guest.bridge.get_cell_comment(5, 0) is not None
                and win_host.bridge.get_cell_hyperlink(8, 0) == "https://hms.example/b"
                and win_guest.bridge.get_cell_hyperlink(7, 0) == "https://hms.example/a"
            ),
            timeout=4000,
        )
        # Scroll position preserved even after resync snapshot
        assert (win_guest.grid_canvas._top_row, win_guest.grid_canvas._left_col) == (12, 4)

        # Instant Guest edit + merge + Ctrl+S with NO intermediate waitUntil -> Host must apply ops BEFORE saving!
        win_guest.bridge.set_cell_input(10, 0, "InstantSaveVal")
        win_guest.bridge.merge_cells(10, 0, 10, 2)
        win_guest.save_file()
        qtbot.waitUntil(
            lambda: (
                win_host_sib.collab_controller.pump_messages() >= 0
                and win_guest.collab_controller.pump_messages() >= 0
                and not win_guest.bridge.is_dirty
            ),
            timeout=4000,
        )
        verify_inst = WorkbookBridge()
        verify_inst.load_workbook(wb_path, record_recent=False)
        assert verify_inst.get_cell_value(10, 0) == "InstantSaveVal"
        assert (10, 0, 10, 2) in verify_inst.merged_ranges()

        # Closing primary Host window while sibling open_new_window() remains keep session & lock alive!
        win_host.close()
        assert sidecar_lock_path(wb_path).exists()
        assert win_host_sib.collab_controller.is_hosting
        assert win_guest.collab_controller.is_guest_connected

        # Sequential non-nested HostApprovalDialog queue drain on sibling Host
        from unittest.mock import patch

        from hms_excel.collab.sync_server import AccessRequest

        req1 = AccessRequest(peer_id="q1", display_name="Queued1", machine_name="PC-Q1", peer_ip="192.168.1.31", requested_ts=time.time(), via_udp=True, has_share_token=True)
        req2 = AccessRequest(peer_id="q2", display_name="Queued2", machine_name="PC-Q2", peer_ip="192.168.1.32", requested_ts=time.time(), via_udp=False, has_share_token=True)
        win_host_sib.collab_controller._pending_access_requests.append(req1)
        prompted_names: list[str] = []
        depth_state = {"cur": 0, "max": 0}
        responded: list[tuple[str, str]] = []

        orig_respond = win_host_sib.collab_controller.respond_access_request

        def _rec_respond(pid: str, decision: str, *, remember_machine: bool = False, reason: str = "") -> bool:
            responded.append((pid, decision))
            return orig_respond(pid, decision, remember_machine=remember_machine, reason=reason)

        class _FakeApprovalDlg:
            def __init__(self, *, requester_name: str, **_kw) -> None:
                self._name = requester_name
                prompted_names.append(requester_name)

            def exec(self) -> int:
                depth_state["cur"] += 1
                depth_state["max"] = max(depth_state["max"], depth_state["cur"])
                if self._name == "Queued1":
                    win_host_sib.collab_controller._pending_access_requests.append(req2)
                    # Re-entrant call while dialog is open must NOT open nested exec()!
                    win_host_sib._drain_lan_approval_dialogs()
                depth_state["cur"] -= 1
                return 1

            def decision(self) -> str:
                return "readonly"

            def remember_machine(self) -> bool:
                return False

        import hms_excel.ui.dialogs as dlg_mod

        with (
            patch.object(dlg_mod, "HostApprovalDialog", _FakeApprovalDlg),
            patch.object(win_host_sib.collab_controller, "respond_access_request", side_effect=_rec_respond),
        ):
            win_host_sib._drain_lan_approval_dialogs()
        assert depth_state["max"] == 1
        assert prompted_names == ["Queued1", "Queued2"]
        assert responded == [("q1", "readonly"), ("q2", "readonly")]
        assert win_host_sib.collab_controller.pending_access_requests == []

        # Simulated Host save failure during Guest close aborts close & keeps Guest dirty!
        orig_host_save = win_host_sib.bridge.save_file_atomic
        win_guest.bridge.set_cell_input(9, 0, "KeepOnSaveFailure")
        win_guest.set_unsaved_prompt_handler(lambda _act: "save")

        def _failing_save(*_a, **_kw):
            raise OSError("Simulated SMB write denied")

        win_host_sib.bridge.save_file_atomic = _failing_save  # type: ignore[method-assign]
        try:
            assert win_guest._confirm_unsaved_changes("close") is False
            assert win_guest.bridge.is_dirty
            notice_low = win_guest.status_bar.notice_text().lower()
            assert "không thể lưu" in notice_low and "simulated smb write denied" in notice_low
        finally:
            win_guest.set_unsaved_prompt_handler(None)
            win_host_sib.bridge.save_file_atomic = orig_host_save  # type: ignore[method-assign]

        # Sudden TCP drop on Guest must BLOCK local direct write to shared_file_path
        win_guest.collab_controller._client.connected = False  # type: ignore[union-attr]
        with pytest.raises(ValueError, match="mất kết nối"):
            win_guest.save_file(wb_path)
        with patch.object(win_guest, "save_file_as_dialog") as mock_save_as:
            assert win_guest.save_file() is None
            assert mock_save_as.call_count == 1
            assert win_guest.bridge.is_read_only
    finally:
        for w in (win_guest, win_other, win_host_sib, win_host):
            if w is not None:
                try:
                    w.close()
                except RuntimeError:
                    pass
        assert not sidecar_lock_path(wb_path).exists()
        assert not sidecar_lock_path(other_path).exists()


def test_review_regressions_autorecover_lan_and_encrypted_prompt_takeover(
    qtbot, tmp_path: Path
) -> None:
    """Cover AutoRecover detaching when source is actively hosted & prompt-protected encrypted failover."""
    from types import SimpleNamespace

    from hms_excel.app import ExcelMainWindow

    live_path = tmp_path / "LiveHosted.xlsx"
    enc_path = tmp_path / "EncPrompt.xlsx"
    snap_path = tmp_path / "snap.xlsx"
    for p, pw in ((live_path, None), (enc_path, "top-secret-pw"), (snap_path, None)):
        b = WorkbookBridge()
        b.set_cell_input(0, 0, p.stem)
        b.save_file_atomic(p, password=pw)

    win_host = ExcelMainWindow()
    win_rec = ExcelMainWindow()
    win_enc = ExcelMainWindow()
    win_enc_fail = ExcelMainWindow()
    qtbot.addWidget(win_host)
    qtbot.addWidget(win_rec)
    qtbot.addWidget(win_enc)
    qtbot.addWidget(win_enc_fail)
    for w in (win_host, win_rec, win_enc, win_enc_fail):
        w.set_lan_path_detector(lambda p: Path(p).parent == tmp_path)

    try:
        # 1. AutoRecover when live_path is hosted detaches current_file_path -> no overwrite hazard!
        win_host.open_file(live_path)
        assert win_host.collab_controller.is_hosting
        fake_snap = SimpleNamespace(
            title=live_path.name,
            workbook_path=snap_path,
            meta_path=tmp_path / "snap.meta.json",
            source_path=live_path,
        )
        win_rec.recover_autorecover_snapshot(fake_snap)
        assert win_rec.bridge.current_file_path is None
        assert win_rec.bridge.is_dirty is True

        # 2. Encrypted failover without cached _encryption_password requires valid password prompt
        win_enc.open_file(enc_path, password="top-secret-pw")
        win_enc.set_access_approval_handler(lambda _p, _n, _h: ("approve", False))
        win_enc_fail.set_shared_open_handler(lambda _p, _l, _a: "request_coedit")
        win_enc_fail.open_file(enc_path, password="top-secret-pw")
        qtbot.waitUntil(
            lambda: (
                win_enc.collab_controller.pump_messages() >= 0
                and win_enc_fail.collab_controller.pump_messages() >= 0
                and win_enc_fail.collab_controller.is_approved
            ),
            timeout=4000,
        )
        # Simulate memory clearing password before Host closes while encrypted file stays on disk
        win_enc_fail.bridge._encryption_password = None
        win_enc.close()
        qtbot.waitUntil(
            lambda: (
                win_enc_fail.collab_controller.pump_messages() >= 0
                and win_enc_fail.bridge.is_read_only
            ),
            timeout=4000,
        )
        # Cancelled prompt must refuse takeover (preserve encryption!)
        win_enc_fail.set_password_prompt_handler(lambda _t, _m: None)
        assert win_enc_fail.takeover_lan_host() is False
        assert win_enc_fail.bridge.is_read_only

        # Valid prompt restores password & promotes safely!
        win_enc_fail.set_password_prompt_handler(lambda _t, _m: "top-secret-pw")
        assert win_enc_fail.takeover_lan_host() is True
        assert win_enc_fail.collab_controller.is_hosting
        win_enc_fail.save_file()
        with pytest.raises(Exception):
            WorkbookBridge().open_file(enc_path)

        # 3. UDP Discovery carries TLS cert_sha256 pin (beacon bound exclusively on live host)
        udp_found = scan_lan_sessions(
            timeout=0.45,
            discovery_port=win_host.collab_controller.hub.beacon_port,
            target_hosts=("127.0.0.1",),
        )
        assert len(udp_found) == 1
        assert udp_found[0].get("cert_sha256") == win_host.collab_controller.hub.cert_sha256

        # 4. Removing Host encryption password clears Guest _encryption_password (never silently re-encrypts!)
        win_ro_reload = ExcelMainWindow()
        win_guest2 = ExcelMainWindow()
        qtbot.addWidget(win_ro_reload)
        qtbot.addWidget(win_guest2)
        win_ro_reload.set_lan_path_detector(lambda p: Path(p).parent == tmp_path)
        win_guest2.set_lan_path_detector(lambda p: Path(p).parent == tmp_path)
        try:
            win_enc_fail.set_access_approval_handler(lambda _p, _n, _h: ("approve", False))
            win_guest2.set_shared_open_handler(lambda _p, _l, _a: "request_coedit")
            win_guest2.open_file(enc_path, password="top-secret-pw")
            qtbot.waitUntil(
                lambda: (
                    win_enc_fail.collab_controller.pump_messages() >= 0
                    and win_guest2.collab_controller.pump_messages() >= 0
                    and win_guest2.collab_controller.is_approved
                ),
                timeout=4000,
            )
            assert win_guest2.bridge.has_encryption_password
            # Host clears password -> Guest must clear _encryption_password immediately!
            win_enc_fail.bridge.set_encryption_password(None)
            win_enc_fail.save_file()
            qtbot.waitUntil(
                lambda: (
                    win_enc_fail.collab_controller.pump_messages() >= 0
                    and win_guest2.collab_controller.pump_messages() >= 0
                    and not win_guest2.bridge.has_encryption_password
                ),
                timeout=4000,
            )
            # Re-encrypt on Host with NEW password on disk -> Read-Only reload must prompt for new password!
            win_ro_reload.set_shared_open_handler(lambda _p, _l, _a: "read_only")
            win_ro_reload.open_file(enc_path)
            assert win_ro_reload.bridge.is_read_only
            win_enc_fail.bridge.set_encryption_password("rotated-pw-99")
            win_enc_fail.save_file()
            win_ro_reload.set_password_prompt_handler(lambda _t, _m: "rotated-pw-99")
            win_ro_reload.reload_shared_workbook()
            assert win_ro_reload.bridge.has_encryption_password
            # Also verify cached OLD password triggers retry prompt when Host rotates to a different password!
            win_enc_fail.bridge.set_encryption_password("rotated-pw-100")
            win_enc_fail.save_file()
            win_ro_reload.set_password_prompt_handler(lambda _t, _m: "rotated-pw-100")
            win_ro_reload.reload_shared_workbook()
            assert win_ro_reload.bridge._encryption_password == "rotated-pw-100"
        finally:
            for wx in (win_ro_reload, win_guest2):
                try:
                    wx.close()
                except RuntimeError:
                    pass
    finally:
        for w in (win_enc_fail, win_enc, win_rec, win_host):
            try:
                w.close()
            except RuntimeError:
                pass
        assert not sidecar_lock_path(live_path).exists()
        assert not sidecar_lock_path(enc_path).exists()


def test_host_starts_while_visible_grid_awaits_garbage_collection(qapp, monkeypatch) -> None:
    """Collecting a visible, unreferenced grid on the hub thread must not deadlock with the GUI thread."""
    from hms_excel.collab import CoAuthorController
    from hms_excel.ui.grid_canvas import GridCanvas

    init_thread = threading.Thread.__init__

    def init_and_collect(self, *args, **kwargs) -> None:
        # Python may collect at any allocation; make it happen at the worst moment
        if kwargs.get("name") == "hms-collab-peer" and gc.isenabled():
            gc.collect()
        init_thread(self, *args, **kwargs)

    gc.collect()
    grid = GridCanvas(WorkbookBridge())
    grid.show()
    qapp.processEvents()
    grid._self_cycle = grid
    monkeypatch.setattr(threading.Thread, "__init__", init_and_collect)
    ctrl = CoAuthorController(WorkbookBridge())
    del grid
    try:
        assert ctrl.start_host(tls=True).startswith("wss://")
        assert gc.isenabled()
    finally:
        ctrl.disconnect_session()
