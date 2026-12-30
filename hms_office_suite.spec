# -*- mode: python ; coding: utf-8 -*-
"""Unified single-COLLECT PyInstaller spec producing all 7 HMS-OFICE executables."""

from __future__ import annotations

import os
from pathlib import Path
import sys

from PyInstaller.utils.hooks import collect_data_files, collect_dynamic_libs, collect_submodules
from PyInstaller.utils.win32.versioninfo import (
    FixedFileInfo,
    StringFileInfo,
    StringStruct,
    StringTable,
    VarFileInfo,
    VarStruct,
    VSVersionInfo,
)

SPEC_ROOT = Path(SPECPATH).resolve()

# HMS-EDATA calculates with the core of HMS-ECELL: take the one just built, not whatever this Python has installed.
ECELL_STAGE = SPEC_ROOT / "ecell" / "build" / "wheel_stage"
if not (ECELL_STAGE / "hms_excel_core").is_dir():
    raise SystemExit(f"HMS-ECELL core missing at {ECELL_STAGE}; run scripts\\package_suite.bat without SKIP_ECELL_BUILD")
sys.path.insert(0, str(ECELL_STAGE))

_SUITE_APPS = [
    ("hms-esuite", SPEC_ROOT / "hms_office" / "hub" / "__main__.py", "hms_esuite.ico", "HMS-ESUITE Productivity Suite Hub"),
    ("hms-edoc", SPEC_ROOT / "hms_office" / "werd" / "__main__.py", "hms_edoc.ico", "HMS-EDOC Word Processor"),
    ("hms-eshow", SPEC_ROOT / "hms_office" / "ppoint" / "__main__.py", "hms_eshow.ico", "HMS-ESHOW Presentation Designer"),
    ("hms-email", SPEC_ROOT / "hms_office" / "outlok" / "__main__.py", "hms_email.ico", "HMS-EMAIL Mail & PIM Client"),
    ("hms-edata", SPEC_ROOT / "hms_office" / "axess" / "__main__.py", "hms_edata.ico", "HMS-EDATA Relational Database"),
    ("hms-eprint", SPEC_ROOT / "hms_office" / "publi" / "__main__.py", "hms_eprint.ico", "HMS-EPRINT Desktop Publisher"),
    ("hms-enote", SPEC_ROOT / "hms_office" / "onote" / "__main__.py", "hms_enote.ico", "HMS-ENOTE Digital Notebook"),
    ("hms-epdf", SPEC_ROOT / "hms_office" / "epdf" / "__main__.py", "hms_epdf.ico", "HMS-EPDF PDF Reader & Editor"),
]


def _make_version_info(exe_stem: str, description: str) -> VSVersionInfo:
    """Build native Windows RT_VERSION (VS_VERSION_INFO) resource matching Office 16 binaries."""
    return VSVersionInfo(
        ffi=FixedFileInfo(
            filevers=(0, 1, 10, 0),
            prodvers=(0, 1, 10, 0),
            mask=0x3F,
            flags=0x0,
            OS=0x40004,
            fileType=0x1,
            subtype=0x0,
            date=(0, 0),
        ),
        kids=[
            StringFileInfo(
                [
                    StringTable(
                        "040904B0",
                        [
                            StringStruct("CompanyName", "HMS Engineering"),
                            StringStruct("FileDescription", description),
                            StringStruct("FileVersion", "0.1.10.0"),
                            StringStruct("InternalName", exe_stem),
                            StringStruct("LegalCopyright", "Copyright (C) 2026 HMS Engineering"),
                            StringStruct("OriginalFilename", f"{exe_stem}.exe"),
                            StringStruct("ProductName", "HMS-ESUITE"),
                            StringStruct("ProductVersion", "0.1.10.0"),
                        ],
                    )
                ]
            ),
            VarFileInfo([VarStruct("Translation", [1033, 1200])]),
        ],
    )

hiddenimports: list[str] = []
hiddenimports += collect_submodules("hms_office")
hiddenimports += collect_submodules("hms_office_core")
hiddenimports += collect_submodules("cryptography")
hiddenimports += collect_submodules("openpyxl")
hiddenimports += collect_submodules("lxml")
hiddenimports += collect_submodules("pymupdf")
hiddenimports += [
    "fitz",
    "sqlite3",
    "imaplib",
    "smtplib",
    "ssl",
    "ctypes.wintypes",
    "PySide6.QtCore",
    "PySide6.QtGui",
    "PySide6.QtWidgets",
    "PySide6.QtSvg",
    "PySide6.QtPrintSupport",
]

binaries: list[tuple[str, str]] = []
binaries += collect_dynamic_libs("hms_office_core")
binaries += collect_dynamic_libs("pymupdf")

datas: list[tuple[str, str]] = [
    (str(SPEC_ROOT / "resources"), "resources"),
]
datas += collect_data_files("hms_office_core")

excludes: list[str] = [
    "tkinter",
    "_tkinter",
    "matplotlib",
    "numpy",
    "pandas",
    "scipy",
    "pytest",
    "_pytest",
    "pydoc",
    "doctest",
    "PySide6.QtWebEngineCore",
    "PySide6.QtWebEngineWidgets",
    "PySide6.QtWebEngineQuick",
    "PySide6.QtWebView",
    "PySide6.QtQuick",
    "PySide6.QtQuickWidgets",
    "PySide6.QtQml",
    "PySide6.QtMultimedia",
    "PySide6.QtMultimediaWidgets",
    "PySide6.Qt3DCore",
    "PySide6.Qt3DRender",
    "PySide6.Qt3DInput",
    "PySide6.Qt3DLogic",
    "PySide6.Qt3DAnimation",
    "PySide6.Qt3DExtras",
    "PySide6.QtCharts",
    "PySide6.QtDataVisualization",
    "PySide6.QtDesigner",
    "PySide6.QtHelp",
    "PySide6.QtPdf",
    "PySide6.QtPdfWidgets",
    "PySide6.QtPositioning",
    "PySide6.QtSensors",
    "PySide6.QtSerialPort",
    "PySide6.QtSpatialAudio",
    "PySide6.QtSql",
    "PySide6.QtStateMachine",
    "PySide6.QtSvgWidgets",
    "PySide6.QtTest",
    "PySide6.QtTextToSpeech",
    "PySide6.QtUiTools",
    "PySide6.QtWebChannel",
    "PySide6.QtWebSockets",
    "PySide6.QtNfc",
    "PySide6.QtBluetooth",
    "PySide6.QtDBus",
    "PySide6.QtNetworkAuth",
    "PySide6.QtRemoteObjects",
    "PySide6.QtScxml",
    "PySide6.QtQuick3D",
    "PySide6.QtGraphs",
    "PySide6.QtGraphsWidgets",
    "PySide6.QtHttpServer",
]

_PRIMARY_ENTRY = _SUITE_APPS[0][1].resolve()

a = Analysis(
    [str(_PRIMARY_ENTRY)],
    pathex=[str(ECELL_STAGE), str(SPEC_ROOT)],
    binaries=binaries,
    datas=datas,
    hiddenimports=sorted(set(hiddenimports)),
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
    noarchive=False,
    optimize=0,
)

_DROP_BINARY_FRAGMENTS = (
    "win32ui",
    "win32pdh",
    "pythonwin",
    "pyarrow",
    "pythonnet",
    "clr_loader",
    "qt6webengine",
    "qt6webview",
    "qt6quick",
    "qt6shadertools",
    "qt6opengl",
    "qt6pdf",
    "qt6multimedia",
    "qt63d",
    "qt6charts",
    "qt6svgwidgets",
    "qt6designer",
    "qt6help",
    "qt6graphs",
    "qt6datavisualization",
    "qt6location",
    "qt6labs",
    "qt6positioning",
    "qt6sensors",
    "qt6serialport",
    "qt6spatialaudio",
    "qt6sql",
    "qt6statemachine",
    "qt6test",
    "qt6texttospeech",
    "qt6uitools",
    "qt6webchannel",
    "qt6websockets",
    "qt6qml",
    "qt6remoteobjects",
    "qt6scxml",
    "qt6networkauth",
    "qt6httpserver",
    "qt6bluetooth",
    "qt6nfc",
    "qt6dbus",
    "qt6virtualkeyboard",
    "qmldbg_",
    "qtvkb",
    "qpdf",
    "opengl32sw.dll",
    "d3dcompiler_47.dll",
)


def _keep_binary(entry: tuple[str, str, str]) -> bool:
    dest_low = entry[0].replace("\\", "/").lower()
    src_low = entry[1].replace("\\", "/").lower()
    if dest_low.startswith(
        (
            "pyside6/qml",
            "pyside6/translations",
            "pyside6/plugins/qmltooling",
            "pyside6/plugins/platforminputcontexts",
            "pythonwin",
        )
    ):
        return False
    if any(frag in dest_low or frag in src_low for frag in _DROP_BINARY_FRAGMENTS):
        return False
    return True


def _keep_data(entry: tuple[str, str, str]) -> bool:
    dest_low = entry[0].replace("\\", "/").lower()
    if dest_low.startswith(("pyside6/qml", "pyside6/translations", "pythonwin")):
        return False
    if dest_low.startswith("pymupdf/") and dest_low.endswith((".lib", ".h", ".def", ".cpp", ".c")):
        return False
    return _keep_binary(entry)


a.binaries = [b for b in a.binaries if _keep_binary(b)]
a.datas = [d for d in a.datas if _keep_data(d)]

# Bundle MSVC CRT DLLs for clean Windows 10/11 machines without VC++ Redistributable installed.
_EXISTING_BIN_LOWER = {b[0].replace("\\", "/").lower() for b in a.binaries}
_CRT_NAMES = (
    "vcruntime140.dll",
    "vcruntime140_1.dll",
    "msvcp140.dll",
    "msvcp140_1.dll",
    "msvcp140_2.dll",
    "concrt140.dll",
)
_CRT_SEARCH_DIRS = [
    Path(sys.base_prefix),
    Path(sys.base_prefix) / "DLLs",
    Path(sys.base_prefix) / "Lib" / "site-packages" / "PySide6",
    Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32",
]
for _crt in _CRT_NAMES:
    if _crt not in _EXISTING_BIN_LOWER:
        for _sdir in _CRT_SEARCH_DIRS:
            _cand = _sdir / _crt
            if _cand.is_file():
                a.binaries.append((_crt, str(_cand), "BINARY"))
                _EXISTING_BIN_LOWER.add(_crt)
                break

pyz = PYZ(a.pure)

_EXES = []
for _exe_stem, _entry_py, _icon_name, _file_desc in _SUITE_APPS:
    _app_scripts = [
        (item[0], str(_entry_py.resolve()), item[2])
        if Path(item[1]).resolve() == _PRIMARY_ENTRY
        else item
        for item in a.scripts
    ]
    _EXES.append(
        EXE(
            pyz,
            _app_scripts,
            [],
            exclude_binaries=True,
            name=_exe_stem,
            debug=False,
            bootloader_ignore_signals=False,
            strip=False,
            upx=False,
            console=False,
            disable_windowed_traceback=False,
            argv_emulation=False,
            target_arch=None,
            codesign_identity=None,
            entitlements_file=None,
            icon=str(SPEC_ROOT / "resources" / "icons" / _icon_name),
            version=_make_version_info(_exe_stem, _file_desc),
            manifest=str(SPEC_ROOT / "resources" / "hms_esuite.manifest"),
        )
    )

coll = COLLECT(
    *_EXES,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="hms-esuite-win64",
)
