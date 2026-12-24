"""LAN/localhost RFC 6455 WebSocket Co-Authoring server, discovery, and file lock coordination."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from hms_excel.collab.lan_share import (
    LAN_DISCOVERY_PORT,
    LOCK_HEARTBEAT_INTERVAL_SEC,
    LOCK_HEARTBEAT_TTL_SEC,
    SUPPORTED_LAN_WORKBOOK_SUFFIXES,
    LanDiscoveryBeacon,
    LanHostLock,
    canonical_path_key,
    choose_primary_lan_ip,
    claim_sidecar_lock,
    detect_lan_ipv4_addresses,
    generate_session_token,
    is_lan_shareable_workbook,
    is_lock_alive,
    is_network_path,
    pick_best_connect_url,
    probe_tcp_reachable,
    read_sidecar_lock,
    refresh_sidecar_heartbeat,
    release_sidecar_lock,
    scan_lan_sessions,
    sidecar_lock_path,
)

if TYPE_CHECKING:
    from hms_excel.collab.sync_server import (
        AccessRequest,
        CoAuthorClient,
        CoAuthorController,
        CoAuthorHub,
        CollabConflict,
    )

_SYNC_SERVER_NAMES = frozenset(
    {"AccessRequest", "CoAuthorClient", "CoAuthorController", "CoAuthorHub", "CollabConflict"}
)

__all__ = [
    "AccessRequest",
    "CoAuthorClient",
    "CoAuthorController",
    "CoAuthorHub",
    "CollabConflict",
    "LAN_DISCOVERY_PORT",
    "LOCK_HEARTBEAT_INTERVAL_SEC",
    "LOCK_HEARTBEAT_TTL_SEC",
    "LanDiscoveryBeacon",
    "LanHostLock",
    "SUPPORTED_LAN_WORKBOOK_SUFFIXES",
    "canonical_path_key",
    "choose_primary_lan_ip",
    "claim_sidecar_lock",
    "detect_lan_ipv4_addresses",
    "generate_session_token",
    "is_lan_shareable_workbook",
    "is_lock_alive",
    "is_network_path",
    "pick_best_connect_url",
    "probe_tcp_reachable",
    "read_sidecar_lock",
    "refresh_sidecar_heartbeat",
    "release_sidecar_lock",
    "scan_lan_sessions",
    "sidecar_lock_path",
]


def __getattr__(name: str) -> Any:
    # The sync server pulls in cryptography, which would slow every launch by about 0.2 s
    if name in _SYNC_SERVER_NAMES:
        from hms_excel.collab import sync_server

        return getattr(sync_server, name)
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
