"""End-to-end packaging, OS registry integration, DirectWrite theme, PE header & asset gate tests."""

from __future__ import annotations

import os
from pathlib import Path
import struct
import subprocess
import zipfile

import pytest
from PySide6.QtWidgets import QApplication

from hms_office.axess.app import AxessMainWindow
from hms_office.axess.db_engine import AxessDatabase
from hms_office.common.os_integration import (
    register_suite_file_associations,
    unregister_suite_file_associations,
)
from hms_office.epdf.app import EPdfMainWindow
from hms_office.hub.app import HubMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.outlok.store import dpapi_protect, dpapi_unprotect
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow

_REPO_ROOT = Path(__file__).resolve().parents[2]


def _read_pe_machine_and_subsystem(exe_path: Path) -> tuple[int, int]:
    raw = exe_path.read_bytes()
    assert raw[:2] == b"MZ"
    e_lfanew = struct.unpack_from("<I", raw, 0x3C)[0]
    assert raw[e_lfanew : e_lfanew + 4] == b"PE\x00\x00"
    machine = struct.unpack_from("<H", raw, e_lfanew + 4)[0]
    opt_off = e_lfanew + 24
    opt_magic = struct.unpack_from("<H", raw, opt_off)[0]
    assert opt_magic == 0x20B  # PE32+ x64
    subsystem = struct.unpack_from("<H", raw, opt_off + 68)[0]
    return machine, subsystem


def test_os_file_associations_roundtrip_and_cleanup() -> None:
    import winreg

    prefix = r"Software\HMSOfficeTestRegistrySuite"
    try:
        reg_stats = register_suite_file_associations(include_ecell=False, class_prefix=prefix)
        assert reg_stats["apps"] == 7
        assert reg_stats["extensions"] >= 20  # .accdb and .mdb are not offered: HMS-EDATA cannot read them
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, f"{prefix}\\.docx") as ek:
            val, _ = winreg.QueryValueEx(ek, "")
            assert val == "HMSEdoc.Document.1.DOCX"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, f"{prefix}\\.pdf") as pk:
            pval, _ = winreg.QueryValueEx(pk, "")
            assert pval == "HMSEpdf.Document.1.PDF"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, f"{prefix}\\HMSEprint.Publication.1.HPUB\\DefaultIcon") as dk:
            ico_val, _ = winreg.QueryValueEx(dk, "")
            assert "hms_hpub.ico" in ico_val.lower()
        unreg_stats = unregister_suite_file_associations(include_ecell=False, class_prefix=prefix)
        assert unreg_stats["apps"] == 7
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, f"{prefix}\\HMSEdoc.Document.1"):
                raise AssertionError("ProgID key should be removed after unregister")
        except OSError:
            pass
    finally:
        # Clean test root key
        from hms_office.common.os_integration import _delete_tree_safe

        _delete_tree_safe(winreg.HKEY_CURRENT_USER, prefix)


def test_all_apps_ribbon_under_1200_across_three_themes(qtbot, tmp_path: Path) -> None:
    from hms_office.common.runtime_paths import SuiteRuntimePaths

    win_classes = [
        ("esuite", HubMainWindow),
        ("edoc", WerdMainWindow),
        ("eshow", PPointMainWindow),
        ("email", OutlokMainWindow),
        ("edata", AxessMainWindow),
        ("eprint", PubliMainWindow),
        ("enote", ONoteMainWindow),
        ("epdf", EPdfMainWindow),
    ]
    for key, cls in win_classes:
        paths = SuiteRuntimePaths(
            app_key=key,
            install_dir=_REPO_ROOT,
            resource_root=_REPO_ROOT,
            data_dir=tmp_path / key,
            portable=False,
        )
        win = cls(runtime_paths=paths)
        qtbot.addWidget(win)
        win.show()
        QApplication.processEvents()
        try:
            for theme_name in ("colorful", "white", "dark"):
                win.apply_office_theme(theme_name)
                QApplication.processEvents()
                assert win.ribbon.max_tab_content_width() <= 1200, f"{key} ({theme_name}) ribbon too wide"
        finally:
            win.close()
            QApplication.processEvents()


def test_svg_assets_zero_text_tags_and_zero_utf8_bom() -> None:
    svgs = list((_REPO_ROOT / "resources").rglob("*.svg"))
    assert len(svgs) >= 56
    text_tag_hits = [str(p) for p in svgs if "<text" in p.read_text(encoding="utf-8", errors="ignore").lower()]
    assert text_tag_hits == []

    bom_hits: list[str] = []
    scan_exts = {".py", ".rs", ".toml", ".bat", ".iss", ".isl", ".spec", ".md"}
    for root_dir in (_REPO_ROOT / "hms_office", _REPO_ROOT / "rust", _REPO_ROOT / "scripts", _REPO_ROOT / "tests", _REPO_ROOT / "tools"):
        for p in root_dir.rglob("*"):
            if p.is_file() and p.suffix.lower() in scan_exts and ".pytest" not in str(p):
                if p.read_bytes()[:3] == b"\xef\xbb\xbf":
                    bom_hits.append(str(p))
    assert bom_hits == []


def test_trilingual_live_switch_persistence_and_ribbon_under_1200(qtbot, tmp_path: Path, monkeypatch) -> None:
    from hms_office.common.i18n import get_suite_language, load_persisted_language
    from hms_office.common.runtime_paths import SuiteRuntimePaths

    monkeypatch.delenv("HMS_ESUITE_LANG", raising=False)
    win_classes = [
        ("esuite", HubMainWindow),
        ("edoc", WerdMainWindow),
        ("eshow", PPointMainWindow),
        ("email", OutlokMainWindow),
        ("edata", AxessMainWindow),
        ("eprint", PubliMainWindow),
        ("enote", ONoteMainWindow),
        ("epdf", EPdfMainWindow),
    ]
    expected_file = {"vi": "Tệp", "en": "File", "ko": "파일"}
    expected_home = {"vi": "Trang chủ", "en": "Home", "ko": "홈"}
    expected_metric_tokens = {
        "edoc": {"vi": "từ", "en": "words", "ko": "단어"},
        "eshow": {"vi": "Trang chiếu", "en": "Slide", "ko": "슬라이드"},
        "email": {"vi": "thư", "en": "messages", "ko": "개"},
        "edata": {"vi": "dòng", "en": "rows", "ko": "행"},
        "eprint": {"vi": "Trang ", "en": "Page ", "ko": "페이지"},
        "enote": {"vi": "khối", "en": "blocks", "ko": "블록"},
        "epdf": {"vi": "trang", "en": "pages", "ko": "페이지"},
    }

    for key, cls in win_classes:
        app_tmp = tmp_path / key
        paths = SuiteRuntimePaths(
            app_key=key,
            install_dir=_REPO_ROOT,
            resource_root=_REPO_ROOT,
            data_dir=app_tmp / "data",
            portable=False,
        )
        assert get_suite_language(paths) == "vi"
        win = cls(runtime_paths=paths)
        qtbot.addWidget(win)
        win.show()
        QApplication.processEvents()
        try:
            assert win._lang == "vi"
            assert win.ribbon.file_btn.text() == "Tệp"
            assert win.ribbon.tab_names()[0] == "Trang chủ"
            assert win.ribbon.max_tab_content_width() <= 1200

            for lang_code in ("en", "ko", "vi"):
                win.apply_language(lang_code)
                QApplication.processEvents()
                assert win._lang == lang_code
                assert load_persisted_language(paths) == lang_code
                assert win.ribbon.file_btn.text() == expected_file[lang_code]
                assert win.ribbon.tab_names()[0] == expected_home[lang_code]
                if key in expected_metric_tokens:
                    assert expected_metric_tokens[key][lang_code] in win.status_metrics.text()
                for theme_name in ("colorful", "white", "dark"):
                    win.apply_office_theme(theme_name)
                    QApplication.processEvents()
                    assert win.ribbon.max_tab_content_width() <= 1200, (
                        f"{key} ({lang_code}/{theme_name}) ribbon too wide: {win.ribbon.max_tab_content_width()}"
                    )
                for rb in win.ribbon.body_stack.findChildren(type(win.ribbon.file_btn)):
                    if rb.property("icon_key"):
                        assert not rb.icon().isNull(), f"{key} missing icon on {rb.text()} ({lang_code})"
        finally:
            win.close()
            QApplication.processEvents()

    iss_text = (_REPO_ROOT / "scripts" / "suite_installer.iss").read_text(encoding="utf-8")
    vi_pos = iss_text.find('Name: "vietnamese"')
    en_pos = iss_text.find('Name: "english"')
    ko_pos = iss_text.find('Name: "korean"')
    assert 0 <= vi_pos < en_pos < ko_pos
    vi_isl = _REPO_ROOT / "scripts" / "languages" / "Vietnamese.isl"
    assert vi_isl.is_file() and "LanguageName=Tiếng Việt" in vi_isl.read_text(encoding="utf-8")


def test_security_and_relational_gates() -> None:
    protected = dpapi_protect("hms-secret-pass")
    assert dpapi_unprotect(protected) == "hms-secret-pass"

    db = AxessDatabase(":memory:")
    try:
        cols, rows = db.execute_sql("SELECT COUNT(*) FROM DonHang")
        assert cols and rows[0][0] >= 2
    finally:
        db.close()


def test_packaged_suite_bundle_pe_subsystem_and_cli_gates() -> None:
    dist_dir = _REPO_ROOT / "dist" / "hms-esuite-win64"
    assert dist_dir.is_dir(), f"Run scripts/package_suite.bat first: {dist_dir}"
    assert not (dist_dir / ".portable").exists()

    # Zero QtWebEngine DLL bloat in main suite _internal
    bloat = [p.name for p in (dist_dir / "_internal").rglob("*WebEngine*")]
    assert bloat == []

    env = {**os.environ, "QT_QPA_PLATFORM": "offscreen"}
    suite_exes = [
        ("hms-esuite.exe", True),
        ("hms-edoc.exe", True),
        ("hms-eshow.exe", True),
        ("hms-email.exe", True),
        ("hms-edata.exe", True),
        ("hms-eprint.exe", True),
        ("hms-enote.exe", True),
        ("hms-epdf.exe", True),
        ("ecell/hms-ecell.exe", False),
    ]
    for rel_exe, run_smoke in suite_exes:
        exe = dist_dir / rel_exe
        assert exe.is_file(), f"Missing packaged exe: {exe}"
        machine, subsystem = _read_pe_machine_and_subsystem(exe)
        assert machine == 0x8664
        assert subsystem == 2  # Windows GUI subsystem

        rv = subprocess.run([str(exe), "--version"], capture_output=True, text=True, env=env, timeout=30, check=True)
        assert "HMS-" in rv.stdout
        rh = subprocess.run([str(exe), "--headless-check"], capture_output=True, text=True, env=env, timeout=30, check=True)
        assert "HEADLESS_CHECK_OK" in rh.stdout
        if rel_exe == "ecell/hms-ecell.exe":
            for lcode in ("vi", "en", "ko"):
                rl = subprocess.run([str(exe), "--lang", lcode, "--headless-check"], capture_output=True, text=True, env=env, timeout=30, check=True)
                assert "HEADLESS_CHECK_OK" in rl.stdout
        if run_smoke:
            rs = subprocess.run([str(exe), "--smoke", "--profile-boot"], capture_output=True, text=True, env=env, timeout=30, check=True)
            assert "[BOOT_PROFILE]" in rs.stdout


def test_portable_zip_and_inno_setup_outputs() -> None:
    zip_path = _REPO_ROOT / "dist" / "HMS-ESUITE-Portable-win64.zip"
    setup_path = _REPO_ROOT / "dist" / "HMS-ESUITE-Setup-win64.exe"
    assert zip_path.is_file() and zip_path.stat().st_size > 10_000_000
    assert setup_path.is_file() and setup_path.stat().st_size > 10_000_000
    with zipfile.ZipFile(zip_path, "r") as zf:
        names = set(zf.namelist())
        assert "HMS-ESUITE-Portable/.portable" in names
        assert "HMS-ESUITE-Portable/ecell/.portable" in names
        assert "HMS-ESUITE-Portable/hms-esuite.exe" in names
        assert "HMS-ESUITE-Portable/ecell/hms-ecell.exe" in names


def test_the_suite_ships_one_version_of_the_excel_core() -> None:
    """HMS-EDATA calculates with the core of HMS-ECELL; once an older one from the build PC was packed with it."""
    dist = Path(__file__).resolve().parents[2] / "dist" / "hms-esuite-win64"
    if not (dist / "hms-edata.exe").is_file():
        pytest.skip("not packaged")
    rel = Path("_internal") / "hms_excel_core" / "hms_excel_core.pyd"
    assert (dist / rel).read_bytes() == (dist / "ecell" / rel).read_bytes()
