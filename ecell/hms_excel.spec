# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller --onedir build specification for HMS-ECELL Windows x64."""

from __future__ import annotations

import glob
import os
import sys
from pathlib import Path

from PyInstaller.utils.hooks import collect_dynamic_libs, collect_submodules
from PyInstaller.utils.win32.versioninfo import (
    FixedFileInfo,
    StringFileInfo,
    StringStruct,
    StringTable,
    VarFileInfo,
    VarStruct,
    VSVersionInfo,
)

def _make_version_info() -> VSVersionInfo:
    """Build native Windows RT_VERSION (VS_VERSION_INFO) matching Office 16 & HMS-ESUITE binaries."""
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
                            StringStruct("FileDescription", "HMS-ECELL Spreadsheet Engine"),
                            StringStruct("FileVersion", "0.1.10.0"),
                            StringStruct("InternalName", "hms-ecell"),
                            StringStruct("LegalCopyright", "Copyright (C) 2026 HMS Engineering"),
                            StringStruct("OriginalFilename", "hms-ecell.exe"),
                            StringStruct("ProductName", "HMS-ESUITE"),
                            StringStruct("ProductVersion", "0.1.10.0"),
                        ],
                    )
                ]
            ),
            VarFileInfo([VarStruct("Translation", [1033, 1200])]),
        ],
    )

SPEC_ROOT = Path(SPECPATH).resolve()
WHEEL_STAGE = SPEC_ROOT / "build" / "wheel_stage"
if WHEEL_STAGE.is_dir():
    sys.path.insert(0, str(WHEEL_STAGE))

pathex = [str(WHEEL_STAGE), str(SPEC_ROOT)] if WHEEL_STAGE.is_dir() else [str(SPEC_ROOT)]

hiddenimports = [
    "hms_excel_core",
    "win32api",
    "win32com.client",
    "win32com.server",
    "win32com.server.factory",
    "win32com.server.policy",
    "win32com.server.util",
    "pythoncom",
    "pywintypes",
    "winerror",
    "scipy.optimize",
    "scipy.stats",
    "numpy",
    "PySide6.QtSvg",
    *collect_submodules("hms_excel"),
]

binaries = [
    *collect_dynamic_libs("hms_excel_core"),
]

datas = [
    (str(SPEC_ROOT / "data" / "excel_spec"), "data/excel_spec"),
    (str(SPEC_ROOT / "resources" / "icons"), "resources/icons"),
    (str(SPEC_ROOT / "resources" / "branding"), "resources/branding"),
]
if (SPEC_ROOT / "hms_excel" / "bin").is_dir():
    datas.append((str(SPEC_ROOT / "hms_excel" / "bin"), "hms_excel/bin"))

excludes = [
    "tkinter",
    "unittest",
    "pytest",
    "_pytest",
    "pluggy",
    "IPython",
    "traitlets",
    "jedi",
    "parso",
    "pygments",
    "prompt_toolkit",
    "rich",
    "pandas",
    "matplotlib",
    "mpl_toolkits",
    "contourpy",
    "kiwisolver",
    "PIL",
    "sqlalchemy",
    "psycopg",
    "psycopg_binary",
    "openpyxl",
    "lxml",
    "pydantic",
    "pydantic_core",
    "aiohttp",
    "tornado",
    "fsspec",
    "paramiko",
    "invoke",
    "yaml",
    "pyreadline3",
    "setuptools",
    "pkg_resources",
    "pythonwin",
    "win32ui",
    "win32u",
    "pywin",
    "pyarrow",
    "pythonnet",
    "clr_loader",
    "PySide6.QtWebEngineCore",
    "PySide6.QtWebEngineWidgets",
    "PySide6.QtWebEngineQuick",
    "PySide6.QtQuick",
    "PySide6.QtQuickWidgets",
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

a = Analysis(
    [str(SPEC_ROOT / "hms_excel" / "__main__.py")],
    pathex=pathex,
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
    noarchive=False,
    optimize=0,
)

# Prune bloated PySide6 QML/WebEngine/Quick artifacts (keeping Qt6Qml.dll + QtQml.pyd for Office.js QJSEngine)
# and drop win32ui/pythonwin (external mfc140u.dll dependency) for clean-Windows portability.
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
    "qt6qmlmodels",
    "qt6qmlmeta",
    "qt6qmlworkerscript",
    "qt6qmllocalstorage",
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
    return _keep_binary(entry)

a.binaries = [b for b in a.binaries if _keep_binary(b)]
a.datas = [d for d in a.datas if _keep_data(d)]

# Ensure MSVC CRT DLLs are present both inside PySide6 and directly in _internal root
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

_ = glob  # retain stdlib helper available for future hook patterns

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="hms-ecell",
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
    icon=str(SPEC_ROOT / "resources" / "icons" / "hms_ecell.ico"),
    version=_make_version_info(),
    manifest=str(SPEC_ROOT / "resources" / "hms_ecell.manifest"),
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="hms-ecell-windows-x64",
)
