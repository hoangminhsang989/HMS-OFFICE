from __future__ import annotations

import hashlib
import io
import os
from pathlib import Path
import struct
import subprocess
import sys
import zipfile

import pytest
from PySide6.QtCore import QEvent, QPointF, Qt
from PySide6.QtGui import QAccessible, QMouseEvent

REPO_ROOT = Path(__file__).resolve().parents[2]
PACKAGED_DIR = REPO_ROOT / "dist" / "hms-ecell-windows-x64"
SETUP_EXE = REPO_ROOT / "dist" / "HMS-ECELL-Setup-win64.exe"

# Windows 10/11 Inbox OS DLLs always present on a clean Win10 1903+ / Win11 install
_WIN_OS_INBOX_DLLS: frozenset[str] = frozenset(
    {
        "kernel32.dll",
        "kernelbase.dll",
        "ntdll.dll",
        "user32.dll",
        "usp10.dll",
        "gdi32.dll",
        "advapi32.dll",
        "shell32.dll",
        "ole32.dll",
        "oleaut32.dll",
        "comdlg32.dll",
        "comctl32.dll",
        "ws2_32.dll",
        "bcrypt.dll",
        "bcryptprimitives.dll",
        "crypt32.dll",
        "ncrypt.dll",
        "secur32.dll",
        "sspcli.dll",
        "sspicli.dll",
        "shlwapi.dll",
        "version.dll",
        "winmm.dll",
        "imm32.dll",
        "uxtheme.dll",
        "dwmapi.dll",
        "dwrite.dll",
        "d2d1.dll",
        "d3d9.dll",
        "d3d11.dll",
        "d3d12.dll",
        "pdh.dll",
        "dxgi.dll",
        "dcomp.dll",
        "winspool.drv",
        "rpcrt4.dll",
        "setupapi.dll",
        "cfgmgr32.dll",
        "powrprof.dll",
        "profapi.dll",
        "userenv.dll",
        "netapi32.dll",
        "wkscli.dll",
        "samcli.dll",
        "mpr.dll",
        "wtsapi32.dll",
        "winsta.dll",
        "psapi.dll",
        "iphlpapi.dll",
        "dnsapi.dll",
        "winhttp.dll",
        "wininet.dll",
        "urlmon.dll",
        "ucrtbase.dll",
        "msvcrt.dll",
        "sechost.dll",
        "shcore.dll",
        "oleacc.dll",
        "uiautomationcore.dll",
        "icu.dll",
        "icuuc.dll",
        "icuin.dll",
        "propsys.dll",
        "credui.dll",
        "cryptui.dll",
        "wintrust.dll",
        "netutils.dll",
        "logoncli.dll",
        "srvcli.dll",
        "dfscli.dll",
        "browcli.dll",
        "authz.dll",
        "activeds.dll",
        "adsldpc.dll",
        "wevtapi.dll",
        "imagehlp.dll",
        "dbghelp.dll",
        "cabinet.dll",
        "msi.dll",
        "opengl32.dll",
        "glu32.dll",
        "msimg32.dll",
        "normaliz.dll",
        "xmllite.dll",
    }
)


def _pe_imported_dlls(pe_path: Path) -> list[str]:
    """Minimal stdlib PE32+ / PE32 Import Directory DLL name parser."""
    data = pe_path.read_bytes()
    if len(data) < 0x40 or data[:2] != b"MZ":
        return []
    pe_off = struct.unpack_from("<I", data, 0x3C)[0]
    if pe_off + 24 >= len(data) or data[pe_off : pe_off + 4] != b"PE\x00\x00":
        return []
    num_sec = struct.unpack_from("<H", data, pe_off + 6)[0]
    opt_size = struct.unpack_from("<H", data, pe_off + 20)[0]
    opt_off = pe_off + 24
    magic = struct.unpack_from("<H", data, opt_off)[0]
    dd_off = opt_off + (112 if magic == 0x20B else 96)
    if dd_off + 16 > opt_off + opt_size:
        return []
    imp_rva, imp_size = struct.unpack_from("<II", data, dd_off + 8)
    if imp_rva == 0 or imp_size == 0:
        return []
    sec_off = opt_off + opt_size
    sections: list[tuple[int, int, int]] = []
    for i in range(num_sec):
        s_off = sec_off + i * 40
        v_size, v_addr, raw_sz, raw_ptr = struct.unpack_from("<IIII", data, s_off + 8)
        sections.append((v_addr, max(v_size, raw_sz), raw_ptr))

    def rva_to_off(rva: int) -> int | None:
        for va, span, ptr in sections:
            if va <= rva < va + span:
                off = ptr + (rva - va)
                return off if 0 <= off < len(data) else None
        return None

    off = rva_to_off(imp_rva)
    if off is None:
        return []
    names: list[str] = []
    while off + 20 <= len(data):
        ilt, _ts, _fc, name_rva, _iat = struct.unpack_from("<IIIII", data, off)
        if ilt == 0 and name_rva == 0:
            break
        n_off = rva_to_off(name_rva)
        if n_off is not None:
            end = data.find(b"\x00", n_off)
            if end > n_off:
                names.append(data[n_off:end].decode("ascii", errors="ignore"))
        off += 20
    return names


def test_threaded_comments_persons_roundtrip_and_dialog(qtbot, tmp_path: Path) -> None:
    from hms_excel.app import ExcelMainWindow

    win = ExcelMainWindow()
    qtbot.addWidget(win)
    win.resize(1200, 760)
    win.show()

    rid = win.bridge.add_threaded_comment(1, 2, "Check variance vs budget", author="Alice")
    reply_id = win.bridge.add_threaded_comment(
        1, 2, "Adjusted in row 8", author="Bob", parent_id=rid
    )
    assert rid and reply_id
    win.bridge.resolve_threaded_comment(rid, True)

    comments = win.bridge.list_threaded_comments("Sheet1")
    assert len(comments) == 2
    assert comments[0]["done"] is True
    assert comments[1]["parent_id"] == rid
    assert len(win.bridge.list_persons()) == 2

    dlg = win.open_threaded_comments_dialog()
    assert dlg.threads_list.count() == 2

    out_xlsx = tmp_path / "threaded.xlsx"
    win.bridge.save_file(out_xlsx)

    with zipfile.ZipFile(out_xlsx, "r") as zf:
        names = [n.lower() for n in zf.namelist()]
        assert "xl/persons/person.xml" in names
        assert any("xl/threadedcomments/threadedcomment" in n for n in names)

    win2 = ExcelMainWindow()
    qtbot.addWidget(win2)
    win2.bridge.open_file(out_xlsx)
    tc2 = win2.bridge.list_threaded_comments("Sheet1")
    assert len(tc2) == 2
    assert tc2[0]["text"] == "Check variance vs budget"
    assert tc2[0]["done"] is True
    assert tc2[1]["parent_id"] == rid

    # Cascade delete & undo
    win2.bridge.delete_threaded_comment(rid)
    assert win2.bridge.list_threaded_comments("Sheet1") == []
    assert win2.bridge.undo() is True
    assert len(win2.bridge.list_threaded_comments("Sheet1")) == 2


def test_coauthoring_two_instances_presence_conflict_and_track_changes(
    qtbot, tmp_path: Path
) -> None:
    from hms_excel.app import ExcelMainWindow

    host_win = ExcelMainWindow()
    guest_win = ExcelMainWindow()
    qtbot.addWidget(host_win)
    qtbot.addWidget(guest_win)

    host_win.bridge.set_cell_input(0, 0, "100")
    host_win.bridge.set_cell_input(0, 1, "200")
    url = host_win.collab_controller.start_host(host="127.0.0.1", port=0, display_name="Alice")
    guest_win.collab_controller.join_session(url, display_name="Bob")

    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and guest_win.bridge.get_cell_value(0, 0) == 100.0
            and guest_win.bridge.get_cell_value(0, 1) == 200.0
            and len(host_win.collab_controller.remote_peers) == 1
        ),
        timeout=3000,
    )

    # Guest bulk-clears B1 via set_range_inputs -> deletion must replicate to Host without clobbering A1
    guest_win.bridge.set_range_inputs([(0, 1, "")])
    qtbot.waitUntil(
        lambda: (
            guest_win.collab_controller.pump_messages() >= 0
            and host_win.collab_controller.pump_messages() >= 0
            and host_win.bridge.get_cell_raw_input(0, 1) is None
        ),
        timeout=3000,
    )
    assert host_win.bridge.get_cell_value(0, 0) == 100.0

    # Track changes on host records remote collaborator edit as trackable change cleanly
    host_win.bridge.set_change_tracking_enabled(True, author="Alice")
    guest_win.bridge.set_selection((1, 2), [(1, 2, 1, 2)])
    guest_win.bridge.set_cell_input(1, 2, "=A1*3")

    qtbot.waitUntil(
        lambda: (
            guest_win.collab_controller.pump_messages() >= 0
            and host_win.collab_controller.pump_messages() >= 0
            and host_win.bridge.get_cell_value(1, 2) == 300.0
            and any(
                p.get("sheet") == "Sheet1" and int(p.get("r0", -1)) == 1 and int(p.get("c0", -1)) == 2
                for p in host_win.collab_controller.remote_peers
            )
        ),
        timeout=3000,
    )

    log = host_win.bridge.list_change_log()
    assert len(log) == 1
    assert log[0]["ref"] == "C2"
    assert log[0]["new_input"] == "=A1*3"

    # Reject change reverts cell cleanly and leaves Accepted/Rejected history intact
    host_win.bridge.reject_change(int(log[0]["id"]))
    assert host_win.bridge.get_cell_raw_input(1, 2) is None
    assert host_win.bridge.list_change_log()[0]["status"] == "rejected"

    # Manual conflict resolution test
    host_win.collab_controller.set_conflict_mode("manual")
    guest_win.collab_controller.set_conflict_mode("manual")
    host_win.bridge.set_change_tracking_enabled(False)

    # Host writes A1=500; Guest pushes stale base_rev=-1 edit A1=999 triggering conflict
    host_win.bridge.set_cell_input(0, 0, "500")
    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and guest_win.bridge.get_cell_value(0, 0) == 500.0
        ),
        timeout=3000,
    )
    assert guest_win.collab_controller.client is not None
    guest_win.collab_controller.client.revision = 0
    guest_win.bridge.set_cell_input(0, 0, "999")
    qtbot.waitUntil(
        lambda: (
            guest_win.collab_controller.pump_messages() >= 0
            and len(guest_win.collab_controller.conflicts) == 1
        ),
        timeout=3000,
    )
    cf = guest_win.collab_controller.conflicts[0]
    assert cf.remote_author == "Alice"
    assert cf.remote_input == "500"
    assert cf.local_input == "999"
    assert guest_win.collab_controller.resolve_conflict(cf.conflict_id, keep_local=False) is True
    assert guest_win.bridge.get_cell_value(0, 0) == 500.0
    qtbot.waitUntil(
        lambda: (
            host_win.collab_controller.pump_messages() >= 0
            and guest_win.collab_controller.pump_messages() >= 0
            and host_win.bridge.get_cell_value(0, 0) == 500.0
        ),
        timeout=3000,
    )

    # UI CoAuthorDialog builds cleanly
    dlg = host_win.open_coauthor_dialog()
    assert dlg.isVisible()

    # Roundtrip saved Track Changes
    tc_xlsx = tmp_path / "tracked.xlsx"
    host_win.bridge.save_file(tc_xlsx)
    host_win.collab_controller.disconnect_session()
    guest_win.collab_controller.disconnect_session()

    check_win = ExcelMainWindow()
    qtbot.addWidget(check_win)
    check_win.bridge.open_file(tc_xlsx)
    assert len(check_win.bridge.list_change_log()) == 1
    assert check_win.bridge.list_change_log()[0]["status"] == "rejected"


def test_xml_digital_signatures_sign_verify_and_tamper_detection(qtbot, tmp_path: Path) -> None:
    from hms_excel.app import ExcelMainWindow
    from hms_excel.security import sign_xlsx_bytes, verify_xlsx_bytes

    win = ExcelMainWindow()
    qtbot.addWidget(win)
    win.bridge.set_cell_input(0, 0, "Approved Budget")
    win.bridge.set_cell_input(0, 1, "42000")
    xlsx_path = tmp_path / "signed_budget.xlsx"
    win.bridge.save_file(xlsx_path)

    signed_bytes, summary = sign_xlsx_bytes(xlsx_path.read_bytes(), signer_name="Idris Signer")
    assert summary["signed_parts_count"] >= 3
    xlsx_path.write_bytes(signed_bytes)

    res = verify_xlsx_bytes(signed_bytes)
    assert len(res) == 1
    assert res[0]["valid"] is True
    assert res[0]["status"] == "valid"
    assert "Idris Signer" in res[0]["subject"]

    # Open in HMS-ECELL + verify DigitalSignaturesDialog status + Backstage Info
    win2 = ExcelMainWindow()
    qtbot.addWidget(win2)
    win2.bridge.open_file(xlsx_path)
    win2.open_backstage("Info")
    assert "Có 1 chữ ký XML" in win2.backstage.info_signatures_label.text()
    win2.close_backstage()

    sig_dlg = win2.open_digital_signatures_dialog()
    assert "Valid (1 signature" in sig_dlg.status_label.text()

    # Tamper xl/workbook.xml byte inside ZIP -> digest verification MUST detect tampering
    tampered_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(signed_bytes), "r") as zin:
        with zipfile.ZipFile(tampered_buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                payload = zin.read(item.filename)
                if item.filename.lower() == "xl/workbook.xml":
                    payload = payload.replace(b"Sheet1", b"SheetX")
                zout.writestr(item.filename, payload)
    tampered_res = verify_xlsx_bytes(tampered_buf.getvalue())
    assert tampered_res[0]["valid"] is False
    assert tampered_res[0]["status"] == "tampered"
    assert any("workbook.xml" in p.lower() for p in tampered_res[0]["mismatched_parts"])

    # Unsupported SignatureMethod URI must be rejected instead of falling back silently
    alg_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(signed_bytes), "r") as zin:
        with zipfile.ZipFile(alg_buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                payload = zin.read(item.filename)
                if item.filename.lower() == "_xmlsignatures/sig1.xml":
                    payload = payload.replace(b"#rsa-sha256", b"#bogus-ecdsa-fake")
                zout.writestr(item.filename, payload)
    alg_res = verify_xlsx_bytes(alg_buf.getvalue())
    assert alg_res[0]["valid"] is False
    assert alg_res[0]["status"] == "unsupported_algorithm"

    # Dirty save auto-strips invalidated signatures without polluting Undo history
    win3 = ExcelMainWindow()
    qtbot.addWidget(win3)
    win3.bridge.open_file(xlsx_path)
    win3.bridge.set_cell_input(0, 2, "EditedBeforeSave")
    auto_stripped = tmp_path / "dirty_save_stripped.xlsx"
    win3.bridge.save_file(auto_stripped)
    assert verify_xlsx_bytes(auto_stripped.read_bytes()) == []
    assert win3.bridge.undo() is True
    assert win3.bridge.get_cell_raw_input(0, 2) is None

    # Dirty edits must invalidate reported UI signature status, and clear updates dialog immediately
    win2.bridge.set_cell_input(0, 2, "Edited")
    sig_dlg.refresh()
    assert "Invalidated" in sig_dlg.status_label.text()
    sig_dlg._on_clear()
    assert "Unsigned" in sig_dlg.status_label.text()
    clean_saved = tmp_path / "edited_saved.xlsx"
    win2.bridge.save_file(clean_saved)
    assert verify_xlsx_bytes(clean_saved.read_bytes()) == []


def test_ink_overlay_document_inspector_and_accessibility_uia(qtbot, tmp_path: Path) -> None:
    from hms_excel.app import ExcelMainWindow

    win = ExcelMainWindow()
    qtbot.addWidget(win)
    win.resize(1200, 760)
    win.show()

    # 1. Populate inspectable content
    win.bridge.set_cell_input(0, 0, "Total")
    win.bridge.set_cell_input(0, 1, "=10+32")
    win.bridge.set_comment(0, 0, "Legacy note", author="Reviewer")
    win.bridge.add_threaded_comment(0, 1, "Formula thread", author="Reviewer")
    win.bridge.add_sheet("HiddenAudit")
    win.bridge.set_sheet_visibility("hidden", sheet="HiddenAudit")
    win.bridge.set_rows_hidden_range(4, 6, True)
    win.bridge.set_custom_part(
        "docProps/core.xml",
        b"<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\"/>",
    )

    # 2. Ink overlay via canvas mouse drag + eraser
    win.execute_command("review.ink_pen")
    assert win.grid_canvas.ink_tool_mode() == "pen"
    for p1, p2 in ((QPointF(100, 80), QPointF(160, 120)),):
        press = QMouseEvent(
            QEvent.Type.MouseButtonPress,
            p1,
            p1,
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
        move = QMouseEvent(
            QEvent.Type.MouseMove,
            p2,
            p2,
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
        rel = QMouseEvent(
            QEvent.Type.MouseButtonRelease,
            p2,
            p2,
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
        )
        win.grid_canvas.mousePressEvent(press)
        win.grid_canvas.mouseMoveEvent(move)
        win.grid_canvas.mouseReleaseEvent(rel)

    strokes = win.bridge.list_ink_strokes()
    assert len(strokes) == 1
    assert len(strokes[0]["points"]) >= 2

    # Save & reopen verifies Ink strokes persisted in OOXML
    ink_path = tmp_path / "ink_and_audit.xlsx"
    win.bridge.save_file(ink_path)
    win2 = ExcelMainWindow()
    qtbot.addWidget(win2)
    win2.resize(1200, 760)
    win2.show()
    win2.bridge.open_file(ink_path)
    assert len(win2.bridge.list_ink_strokes()) == 1

    # 3. QAccessible UIA inspection
    iface = QAccessible.queryAccessibleInterface(win2.grid_canvas)
    assert iface is not None
    assert iface.role() == QAccessible.Role.Table
    assert "Spreadsheet Grid" in iface.text(QAccessible.Text.Name)
    assert iface.childCount() >= 2
    child0 = iface.child(0)
    assert child0 is not None
    assert child0.role() == QAccessible.Role.Cell
    assert "A1" in child0.text(QAccessible.Text.Name)
    assert child0.text(QAccessible.Text.Value) == "Total"
    acc_dlg = win2.open_accessibility_checker_dialog()
    assert acc_dlg.findings_list.count() >= 1

    # 4. Document Inspector scrubs everything cleanly and supports Undo
    insp_dlg = win2.open_document_inspector_dialog()
    assert "1 found" in insp_dlg._count_labels["ink"].text()
    insp_dlg.remove_btn.click()
    after = win2.bridge.inspect_document()
    assert after["comments_count"] == 0
    assert after["threaded_comments_count"] == 0
    assert after["ink_strokes_count"] == 0
    assert after["hidden_sheets_count"] == 0
    assert after["hidden_rows_cols_count"] == 0
    assert after["doc_props_parts_count"] == 0

    assert win2.bridge.undo() is True
    restored = win2.bridge.inspect_document()
    assert restored["ink_strokes_count"] == 1
    assert restored["comments_count"] == 1
    assert restored["hidden_sheets_count"] == 1

    # 5. Freeze-pane ink transformation keeps frozen-pane coords independent of scroll offset
    win2.bridge.set_freeze_panes(2, 1)
    win2.grid_canvas._top_row = 5
    win2.grid_canvas._left_col = 4
    sx_frozen, sy_frozen = win2.grid_canvas._screen_to_sheet_point(
        QPointF(float(win2.grid_canvas._row_header_width()) + 10.0, float(win2.grid_canvas._col_header_height()) + 8.0)
    )
    assert sx_frozen < 20.0 and sy_frozen < 20.0

    # 6. Deleting canvas invalidates GridCellAccessible cleanly via shiboken6.isValid
    from hms_excel.ui.accessibility import GridCellAccessible
    from hms_excel.ui.grid_canvas import GridCanvas
    import shiboken6

    ephemeral_grid = GridCanvas(win2.bridge)
    ephemeral_cell = GridCellAccessible(ephemeral_grid, 0, 0)
    assert ephemeral_cell.isValid() is True
    shiboken6.delete(ephemeral_grid)
    assert ephemeral_cell.isValid() is False


def test_windows_directwrite_review_ribbon_width_under_1200() -> None:
    """Verify Review & all core tabs fit <= 1200px under native Windows DirectWrite text metrics."""
    code = (
        "import sys\n"
        "from PySide6.QtWidgets import QApplication\n"
        "from hms_excel.app import ExcelMainWindow\n"
        "app = QApplication([])\n"
        "w = ExcelMainWindow()\n"
        "w.resize(1200, 760)\n"
        "w.show()\n"
        "app.processEvents()\n"
        "w.ribbon.ensure_all_tabs_built()\n"
        "app.processEvents()\n"
        "for tid in ('Home', 'Insert', 'Data', 'Review', 'View', 'Developer'):\n"
        "    w.ribbon.select_tab(tid)\n"
        "    app.processEvents()\n"
        "    rw = w.ribbon.minimumSizeHint().width()\n"
        "    dw = w.ribbon._stack.currentWidget().minimumSizeHint().width()\n"
        "    print(tid, rw, dw)\n"
        "    assert rw <= 1200 and dw <= 1200, f'{tid} overflow under DirectWrite: rw={rw}, dw={dw}'\n"
        "w.close()\n"
    )
    env = dict(os.environ)
    env.pop("QT_QPA_PLATFORM", None)
    env["PYTHONPATH"] = f"{REPO_ROOT}{os.pathsep}{REPO_ROOT / 'build' / 'wheel_stage'}"
    proc = subprocess.run(
        [sys.executable, "-c", code],
        cwd=str(REPO_ROOT),
        env=env,
        capture_output=True,
        text=True,
        timeout=30,
    )
    assert proc.returncode == 0, proc.stdout + "\n" + proc.stderr
    assert "Review" in proc.stdout


def test_packaged_bundle_clean_windows_dependencies_and_size() -> None:
    """When packaged bundle exists, verify zero mfc140u.dll / WebEngine bloat and clean PE imports."""
    if not PACKAGED_DIR.is_dir():
        pytest.skip("packaged dist/hms-ecell-windows-x64 not built yet")

    internal = PACKAGED_DIR / "_internal"
    assert not any(PACKAGED_DIR.rglob("win32ui*.pyd")), "win32ui.pyd must be excluded (pulls mfc140u.dll)"
    assert not (internal / "PySide6" / "qml").exists(), "PySide6/qml bloat must be pruned"
    assert not (internal / "PySide6" / "Qt6WebEngineCore.dll").exists(), "Qt6WebEngineCore.dll must be pruned"
    assert any(PACKAGED_DIR.rglob("Qt6Qml.dll")), "Qt6Qml.dll must stay bundled for Office.js QJSEngine"

    bundled_dlls = {p.name.lower() for p in PACKAGED_DIR.rglob("*") if p.is_file() and p.suffix.lower() in (".dll", ".pyd")}
    assert "msvcp140.dll" in bundled_dlls
    assert "vcruntime140.dll" in bundled_dlls

    missing: dict[str, list[str]] = {}
    for pe in PACKAGED_DIR.rglob("*"):
        if pe.is_file() and pe.suffix.lower() in (".exe", ".dll", ".pyd"):
            for imp in _pe_imported_dlls(pe):
                low = imp.lower()
                if low == "mfc140u.dll":
                    missing.setdefault(str(pe.relative_to(PACKAGED_DIR)), []).append(imp)
                elif (
                    low not in bundled_dlls
                    and low not in _WIN_OS_INBOX_DLLS
                    and not low.startswith(("api-ms-win-", "ext-ms-win-"))
                ):
                    missing.setdefault(str(pe.relative_to(PACKAGED_DIR)), []).append(imp)

    assert not missing, f"External non-OS DLL dependencies found in packaged bundle: {missing}"
    if SETUP_EXE.is_file():
        size_mb = SETUP_EXE.stat().st_size / (1024.0 * 1024.0)
        assert size_mb < 155.0, f"Setup EXE bloated to {size_mb:.1f} MB (budget < 155 MB)"
