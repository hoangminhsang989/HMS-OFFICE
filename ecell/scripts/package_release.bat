@echo off
setlocal enabledelayedexpansion

set "SCRIPT_DIR=%~dp0"
for %%I in ("%SCRIPT_DIR%..") do set "REPO_ROOT=%%~fI"

pushd "%REPO_ROOT%" || exit /b 1

set "CARGO_NET_OFFLINE=true"
set "PYO3_USE_ABI3_FORWARD_COMPATIBILITY=1"

if exist "tools\xll_bridge32\build_x86_host.bat" (
    echo [0/6] Building 32-bit x86 XLL IPC bridge binaries...
    call "tools\xll_bridge32\build_x86_host.bat"
    if errorlevel 1 (
        popd
        exit /b 1
    )
)
if not exist "hms_excel\bin\hms_xll_host32.exe" (
    echo ERROR: hms_excel\bin\hms_xll_host32.exe missing
    popd
    exit /b 1
)
if not exist "hms_excel\bin\xlcall32.dll" (
    echo ERROR: hms_excel\bin\xlcall32.dll missing
    popd
    exit /b 1
)
echo [0.5/6] Building COM TypeLib (hms_excel\bin\hms_excel.tlb)...
python tools\build_typelib.py
if errorlevel 1 (
    popd
    exit /b 1
)
if not exist "hms_excel\bin\hms_excel.tlb" (
    echo ERROR: hms_excel\bin\hms_excel.tlb missing
    popd
    exit /b 1
)

if exist "build\wheelhouse" rmdir /s /q "build\wheelhouse"
if exist "build\wheel_stage" rmdir /s /q "build\wheel_stage"
mkdir "build\wheelhouse" || exit /b 1
mkdir "build\wheel_stage" || exit /b 1

echo [1/6] Building release wheel with maturin (offline)...
python -m maturin build --release --offline --out "build\wheelhouse"
if errorlevel 1 (
    popd
    exit /b 1
)

set "BUILT_WHEEL="
for %%W in ("build\wheelhouse\*.whl") do set "BUILT_WHEEL=%%~fW"
if not defined BUILT_WHEEL (
    echo ERROR: No wheel produced in build\wheelhouse
    popd
    exit /b 1
)

echo [2/6] Staging release hms_excel_core from %BUILT_WHEEL% without overwriting editable install...
python -c "import pathlib, zipfile; whl = pathlib.Path(r'%BUILT_WHEEL%'); dst = pathlib.Path(r'build\wheel_stage'); z = zipfile.ZipFile(whl); [z.extract(m, dst) for m in z.namelist() if m.startswith('hms_excel_core/')]"
if errorlevel 1 (
    popd
    exit /b 1
)

echo [3/6] Packaging standalone directory via PyInstaller...
python -m PyInstaller --noconfirm --clean hms_excel.spec
if errorlevel 1 (
    popd
    exit /b 1
)

echo [4/6] Verifying packaged binary...
if not exist "dist\hms-ecell-windows-x64\hms-ecell.exe" (
    echo ERROR: dist\hms-ecell-windows-x64\hms-ecell.exe missing
    popd
    exit /b 1
)

"dist\hms-ecell-windows-x64\hms-ecell.exe" --version
if errorlevel 1 (
    popd
    exit /b 1
)

"dist\hms-ecell-windows-x64\hms-ecell.exe" --headless-check
if errorlevel 1 (
    popd
    exit /b 1
)

"dist\hms-ecell-windows-x64\hms-ecell.exe" --smoke --profile-boot
if errorlevel 1 (
    popd
    exit /b 1
)

echo [5/6] Creating Portable ZIP bundle (dist\HMS-ECELL-Portable-win64.zip)...
if exist "build\portable_stage" rmdir /s /q "build\portable_stage"
if exist "dist\HMS-ECELL-Portable-win64.zip" del /f /q "dist\HMS-ECELL-Portable-win64.zip"
python -c "import pathlib, shutil, zipfile; src = pathlib.Path('dist/hms-ecell-windows-x64'); dst_root = pathlib.Path('build/portable_stage/hms-ecell'); shutil.copytree(src, dst_root); (dst_root / '.portable').write_text('portable\n', encoding='utf-8'); zpath = pathlib.Path('dist/HMS-ECELL-Portable-win64.zip'); zf = zipfile.ZipFile(zpath, 'w', compression=zipfile.ZIP_DEFLATED, compresslevel=6); [zf.write(p, p.relative_to('build/portable_stage')) for p in sorted(pathlib.Path('build/portable_stage').rglob('*')) if p.is_file()]; zf.close()"
if errorlevel 1 (
    popd
    exit /b 1
)

set "ISCC_EXE=C:\Program Files (x86)\Inno Setup 6\ISCC.exe"
if exist "%ISCC_EXE%" (
    echo [6/6] Compiling Windows installer via Inno Setup 6...
    "%ISCC_EXE%" "scripts\installer.iss"
    if errorlevel 1 (
        popd
        exit /b 1
    )
    if not exist "dist\HMS-ECELL-Setup-win64.exe" (
        echo ERROR: dist\HMS-ECELL-Setup-win64.exe missing
        popd
        exit /b 1
    )
    echo Packaging complete: dist\hms-ecell-windows-x64\hms-ecell.exe, dist\HMS-ECELL-Portable-win64.zip, and dist\HMS-ECELL-Setup-win64.exe
) else (
    echo NOTE: Inno Setup 6 ISCC.exe not found; skipped installer build.
    echo Packaging complete: dist\hms-ecell-windows-x64\hms-ecell.exe and dist\HMS-ECELL-Portable-win64.zip
)
popd
exit /b 0
