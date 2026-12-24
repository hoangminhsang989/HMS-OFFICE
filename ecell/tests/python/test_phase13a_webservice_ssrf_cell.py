"""Phase 13A tests: SSRF-hardened net_security, live WEBSERVICE, Trust Bar, FILTERXML & CELL parity."""

from __future__ import annotations

from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import socket
import threading
from typing import Any

import pytest


def _start_test_server(handler_cls: type[BaseHTTPRequestHandler]) -> tuple[ThreadingHTTPServer, int]:
    srv = ThreadingHTTPServer(("127.0.0.1", 0), handler_cls)
    port = int(srv.server_address[1])
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    return srv, port


def test_phase13a_net_security_ssrf_dns_pinning_redirect_and_caps(monkeypatch: pytest.MonkeyPatch) -> None:
    from hms_excel.net_security import safe_http_fetch, validate_web_url

    # 1. Scheme, whitespace, userinfo & SSRF IP literal / metadata rejections
    for bad_url in (
        "",
        "not-a-url",
        "file:///C:/Windows/win.ini",
        "ftp://example.com/a.xml",
        "https://user:secret@example.com/feed.xml",
        "http://127.0.0.1/secret",
        "http://2130706433/secret",
        "http://0x7f000001/secret",
        "http://[::ffff:127.0.0.1]/secret",
        "http://169.254.169.254/latest/meta-data/",
        "http://metadata.google.internal/computeMetadata/v1/",
        "http://10.0.0.1/internal",
        "http://100.64.0.1/cgnat",
        "http://017700000001/octal",
        "http://0177.0.0.1/dotted-octal",
        "http://0251.254.169.254/latest/meta-data/",
        "http://0x7f.0.0.1/dotted-hex",
        "http://127.1/shorthand",
        "http://metadata.google.internal./computeMetadata/v1/",
        "http://93.184.216.34:0/port0",
        "https://example.com/has space",
    ):
        with pytest.raises(ValueError):
            validate_web_url(bad_url)

    # 2. Real local HTTP server: default policy MUST reject 127.0.0.1
    class _Handler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
            return

        def do_GET(self) -> None:  # noqa: N802
            if self.path == "/ok":
                body = b"<root><price>42.5</price></root>"
                self.send_response(200)
                self.send_header("Content-Type", "application/xml; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            elif self.path == "/redir-ssrf":
                self.send_response(302)
                self.send_header("Location", "http://169.254.169.254/latest/meta-data/")
                self.end_headers()
            elif self.path == "/redir-ok":
                self.send_response(302)
                self.send_header("Location", "/ok")
                self.end_headers()
            elif self.path == "/big":
                body = b"x" * 2048
                self.send_response(200)
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            else:
                self.send_response(404)
                self.end_headers()

    srv, port = _start_test_server(_Handler)
    try:
        with pytest.raises(ValueError):
            safe_http_fetch(f"http://127.0.0.1:{port}/ok")

        # Ignored env HTTP_PROXY even when allowlisted locally
        monkeypatch.setenv("HTTP_PROXY", "http://127.0.0.1:9")
        monkeypatch.setenv("HTTPS_PROXY", "http://127.0.0.1:9")

        raw, hdrs, final_url = safe_http_fetch(
            f"http://127.0.0.1:{port}/redir-ok",
            lan_allowlist=("127.0.0.1",),
            timeout=5.0,
        )
        assert b"<price>42.5</price>" in raw
        assert "xml" in hdrs.get("content-type", "")
        assert final_url.endswith("/ok")

        # Redirect from allowlisted server into cloud metadata IP MUST be blocked
        with pytest.raises(ValueError, match="metadata|Blocked"):
            safe_http_fetch(
                f"http://127.0.0.1:{port}/redir-ssrf",
                lan_allowlist=("127.0.0.1",),
                timeout=5.0,
            )

        # Default sensitive header keys MUST strip Authorization/Cookie across origin change
        captured_hdrs: dict[str, str] = {}

        class _CrossOriginTarget(BaseHTTPRequestHandler):
            def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
                return

            def do_GET(self) -> None:  # noqa: N802
                captured_hdrs.update({k.lower(): v for k, v in self.headers.items()})
                self.send_response(200)
                self.send_header("Content-Length", "2")
                self.end_headers()
                self.wfile.write(b"ok")

        class _Redirector(BaseHTTPRequestHandler):
            def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
                return

            def do_GET(self) -> None:  # noqa: N802
                self.send_response(302)
                self.send_header("Location", f"http://localhost:{srv2_port}/landing")
                self.end_headers()

        srv2, srv2_port = _start_test_server(_CrossOriginTarget)
        srv1, srv1_port = _start_test_server(_Redirector)
        try:
            body_x, _, _ = safe_http_fetch(
                f"http://127.0.0.1:{srv1_port}/start",
                headers={"Authorization": "Bearer secret", "Cookie": "sid=1", "X-Custom": "keep"},
                lan_allowlist=("127.0.0.1", "localhost"),
                timeout=5.0,
            )
            assert body_x == b"ok"
            assert "authorization" not in captured_hdrs
            assert "cookie" not in captured_hdrs
            assert captured_hdrs.get("x-custom") == "keep"
        finally:
            srv1.shutdown()
            srv1.server_close()
            srv2.shutdown()
            srv2.server_close()

        # Max byte cap enforced strictly
        with pytest.raises(ValueError, match="exceeded max allowed size"):
            safe_http_fetch(
                f"http://127.0.0.1:{port}/big",
                lan_allowlist=("127.0.0.1",),
                max_bytes=512,
                timeout=5.0,
            )

        # 3. DNS-rebinding TOCTOU defense: TCP connect uses validated pinned IP directly, never re-calls getaddrinfo
        getaddr_calls = 0

        def _fake_getaddrinfo(host: Any, port_arg: Any, *args: Any, **kwargs: Any) -> list[Any]:
            nonlocal getaddr_calls
            if host == "rebind.example.test":
                getaddr_calls += 1
                if getaddr_calls == 1:
                    return [(socket.AF_INET, socket.SOCK_STREAM, 6, "", ("93.184.216.34", port))]
                return [(socket.AF_INET, socket.SOCK_STREAM, 6, "", ("127.0.0.1", port))]
            raise OSError("unexpected DNS lookup")

        connected_addrs: list[tuple[str, int]] = []

        class _FakeSock:
            def close(self) -> None:
                pass

        def _fake_create_conn(addr: tuple[str, int], timeout: float | None = None) -> _FakeSock:
            connected_addrs.append((str(addr[0]), int(addr[1])))
            raise OSError("stop after pinned connect assertion")

        monkeypatch.setattr(socket, "getaddrinfo", _fake_getaddrinfo)
        monkeypatch.setattr(socket, "create_connection", _fake_create_conn)
        with pytest.raises((OSError, ValueError)):
            safe_http_fetch(f"http://rebind.example.test:{port}/ok", timeout=2.0)
        assert getaddr_calls == 1
        assert connected_addrs == [("93.184.216.34", port)]
    finally:
        srv.shutdown()
        srv.server_close()


def test_phase13a_bridge_live_webservice_trust_bar_backstage_and_cell_parity(
    qtbot: Any,
    tmp_path: Any,
) -> None:
    from hms_excel.app import ExcelMainWindow
    from hms_excel.net_security import safe_http_fetch

    hits = 0

    class _XmlFeedHandler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
            return

        def do_GET(self) -> None:  # noqa: N802
            nonlocal hits
            route = self.path.split("?", 1)[0]
            if route == "/feed.xml":
                hits += 1
                body = (
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<feed><item id="1"><price>19.5</price></item>'
                    '<item id="2"><price>42.5</price></item>'
                    f"<hit>{hits}</hit></feed>"
                ).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/xml; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            elif self.path == "/huge.txt":
                body = b"z" * 32_768
                self.send_response(200)
                self.send_header("Content-Type", "text/plain")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            else:
                self.send_response(404)
                self.end_headers()

    srv, port = _start_test_server(_XmlFeedHandler)
    try:
        win = ExcelMainWindow(user_data_dir=tmp_path / "ud")
        qtbot.addWidget(win)
        win.show()
        bridge = win.bridge

        # Production default handler MUST block localhost / SSRF targets even when trusted
        bridge.set_external_webservice_enabled(True)
        bridge.set_cell_input(0, 5, f'=WEBSERVICE("http://127.0.0.1:{port}/feed.xml")')
        assert bridge.get_cell_value(0, 5) == "#VALUE!"
        assert hits == 0
        bridge.set_cell_input(0, 5, "")

        # Now install allowlisted test transport over safe_http_fetch and reset to default disabled state
        bridge.new_workbook()
        bridge.set_webservice_handler(
            lambda u: safe_http_fetch(u, lan_allowlist=("127.0.0.1",), timeout=5.0)[0].decode(
                "utf-8-sig", errors="replace"
            )
        )
        assert not bridge.external_webservice_enabled

        url = f"http://127.0.0.1:{port}/feed.xml"
        bridge.set_cell_input(0, 0, f'=WEBSERVICE("{url}")')
        bridge.set_cell_input(0, 1, '=FILTERXML(A1, "//item[@id=\'2\']/price")')
        bridge.set_cell_input(0, 2, '=FILTERXML(A1, "//hit")')
        assert bridge.get_cell_value(0, 0) == "#VALUE!"
        assert bridge.get_cell_value(0, 1) == "#VALUE!"
        assert hits == 0
        assert url in bridge.blocked_webservice_urls()
        assert win.external_trust_bar.isVisibleTo(win)

        # Clicking Trust Bar "Enable Content" activates WEBSERVICE, hides bar, evaluates live XML
        win.external_trust_enable_btn.click()
        assert bridge.external_webservice_enabled
        assert not win.external_trust_bar.isVisibleTo(win)
        assert bridge.get_cell_value(0, 1) == pytest.approx(42.5)
        assert bridge.get_cell_value(0, 2) == pytest.approx(1.0)
        assert hits == 1

        # Unrelated edit uses cached response (no duplicate HTTP request)
        bridge.set_cell_input(2, 0, "99")
        assert hits == 1
        assert bridge.get_cell_value(0, 2) == pytest.approx(1.0)

        # Explicit recalculate clears WEBSERVICE cache & re-fetches
        bridge.recalculate()
        assert hits == 2
        assert bridge.get_cell_value(0, 2) == pytest.approx(2.0)

        # Backstage checkbox mirrors and toggles external WEBSERVICE state
        bs = win.backstage
        bs.refresh()
        assert bs.external_webservice_chk.isChecked()
        bs.external_webservice_chk.setChecked(False)
        assert not bridge.external_webservice_enabled
        assert bridge.get_cell_value(0, 0) == "#VALUE!"
        bs.external_webservice_chk.setChecked(True)
        assert bridge.external_webservice_enabled

        # 32,767-char boundary via real HTTP
        bridge.set_cell_input(1, 0, f'=WEBSERVICE("http://127.0.0.1:{port}/huge.txt")')
        assert bridge.get_cell_value(1, 0) == "#VALUE!"

        # CELL("protect") + CELL("filename") before & after save_file / AutoRecover snapshot
        bridge.rename_sheet("Sheet1", "Q1 Report")
        bridge.apply_style_range(0, 4, 0, 4, '{"protection":{"locked":false}}')
        bridge.set_cell_input(3, 0, '=CELL("protect", E1)')
        bridge.set_cell_input(3, 1, '=CELL("protect", D1)')
        bridge.set_cell_input(3, 2, '=CELL("filename", A1)')
        assert bridge.get_cell_value(3, 0) == 0.0
        assert bridge.get_cell_value(3, 1) == 1.0
        assert bridge.get_cell_value(3, 2) == ""

        out_path = tmp_path / "Phase 13A Book.xlsx"
        win.save_file(out_path)
        expected_fname = f"{out_path.parent}\\[{out_path.name}]Q1 Report"
        assert bridge.get_cell_value(3, 2) == expected_fname

        # AutoRecover snapshot must NOT overwrite CELL("filename") source_path
        snap_path = tmp_path / "autorecover_snap.xlsx"
        bridge.export_autorecover_snapshot(snap_path)
        bridge.recalculate()
        assert bridge.get_cell_value(3, 2) == expected_fname

        # Opening a workbook MUST reset trust gate back to disabled (default-deny)
        win.open_file(out_path)
        assert not bridge.external_webservice_enabled
        assert url in bridge.blocked_webservice_urls()
        assert bridge.get_cell_value(0, 0) == "#VALUE!"
        assert win.external_trust_bar.isVisibleTo(win)

        # Template (.xltx) MUST clear source_path so CELL("filename") == "" until saved
        tpl_path = tmp_path / "tpl_cell.xltx"
        tpl_wb = bridge._wb.__class__()
        tpl_wb.set_cell_input("Sheet1", 0, 0, "seed")
        tpl_wb.set_cell_input("Sheet1", 0, 1, '=CELL("filename", A1)')
        tpl_wb.save_xlsx(str(tpl_path))
        bridge.new_from_template(tpl_path)
        assert bridge.get_cell_value(0, 1) == ""

        # CSV export (save_file *.csv) and import MUST update source_path & re-wire web handler
        csv_path = tmp_path / "out_data.csv"
        bridge.set_cell_input(0, 0, "hello")
        bridge.save_file(csv_path)
        assert f"[{csv_path.name}]Sheet1" in str(bridge.get_cell_value(0, 1))
        bridge.import_csv(csv_path)
        assert not bridge.external_webservice_enabled
        bridge.set_external_webservice_enabled(True)
        bridge.set_cell_input(1, 0, f'=WEBSERVICE("http://127.0.0.1:{port}/feed.xml")')
        assert bridge.get_cell_value(1, 0) != "#VALUE!"

        # Bulk wave >= 140 WEBSERVICE formulas via set_cells_bulk, set_cell_input & recalculate MUST NOT deadlock GIL/Rayon
        bridge.new_workbook()
        bridge.set_external_webservice_enabled(True)
        bulk = [(r, 0, f'=WEBSERVICE("http://127.0.0.1:{port}/feed.xml?i={r}")') for r in range(140)]
        bridge.set_cells_bulk(bulk, auto_recalc=True)
        bridge.recalculate()
        bridge.set_cell_input(140, 0, '=FILTERXML(A140, "//item[@id=\'2\']/price")')
        assert bridge.get_cell_value(140, 0) == pytest.approx(42.5)
    finally:
        srv.shutdown()
        srv.server_close()
