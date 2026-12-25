@echo off
setlocal enabledelayedexpansion

pushd "%~dp0\.."
if errorlevel 1 exit /b 1

set "CARGO_NET_OFFLINE=true"
set "PYO3_USE_ABI3_FORWARD_COMPATIBILITY=1"

rem Set SKIP_ECELL_BUILD=1 to reuse an existing ecell\dist build.
if not "%SKIP_ECELL_BUILD%"=="1" (
    echo [0/6] Building HMS-ECELL...
    call "ecell\scripts\package_release.bat"
    if errorlevel 1 (
        popd
        exit /b 1
    )
)
if not exist "ecell\dist\hms-ecell-windows-x64\hms-ecell.exe" (
    echo ERROR: Built HMS-ECELL distribution missing at ecell\dist\hms-ecell-windows-x64\hms-ecell.exe
    popd
    exit /b 1
)

echo [1/6] Building hms_office_core release wheel (offline)...
if exist "build\wheelhouse" rmdir /s /q "build\wheelhouse"
mkdir "build\wheelhouse"
python -m maturin build --release --offline --out "build\wheelhouse"
if errorlevel 1 (
    popd
    exit /b 1
)
python -m pip install --no-index --find-links "build\wheelhouse" --force-reinstall --no-deps hms-office
if errorlevel 1 (
    popd
    exit /b 1
)

echo [2/6] Building unified 8-app PyInstaller bundle (dist\hms-esuite-win64)...
if exist "build\pyinstaller" rmdir /s /q "build\pyinstaller"
if exist "dist\hms-esuite-win64" rmdir /s /q "dist\hms-esuite-win64"
python -m PyInstaller --noconfirm --clean --workpath "build\pyinstaller" --distpath "dist" "hms_office_suite.spec"
if errorlevel 1 (
    popd
    exit /b 1
)

echo [3/6] Integrating built HMS-ECELL runtime into suite bundle...
python -c "import pathlib, shutil; dst = pathlib.Path('dist/hms-esuite-win64/ecell'); shutil.rmtree(dst, ignore_errors=True); shutil.copytree('ecell/dist/hms-ecell-windows-x64', dst); [p.unlink(missing_ok=True) for p in [pathlib.Path('dist/hms-esuite-win64/.portable'), dst / '.portable']]"
if errorlevel 1 (
    popd
    exit /b 1
)

rem Signing: set HMS_SIGN_SCRIPT to the script that signs the files it is given (ky.ps1 of the HMS signing service).
rem Without it the packages are built unsigned, as before.
set "ISCC_SIGN="
if defined HMS_SIGN_SCRIPT (
    echo [3.5/6] Signing the HMS programs...
    powershell -NoProfile -ExecutionPolicy Bypass -Command "$f = @(Get-ChildItem 'dist\hms-esuite-win64' -Recurse -File | Where-Object { $_.Name -match '^hms[-_].*\.(exe|pyd|dll)$' } | ForEach-Object FullName); if ($f.Count -lt 12) { throw 'HMS files missing' }; & $env:HMS_SIGN_SCRIPT @f; exit $LASTEXITCODE"
    if errorlevel 1 (
        echo ERROR: signing failed
        popd
        exit /b 1
    )
    set ISCC_SIGN=/DSigned "/Shms=powershell -NoProfile -ExecutionPolicy Bypass -File $q%HMS_SIGN_SCRIPT%$q $f"
)

echo [4/6] Smoke-verifying all 9 packaged executables (--version and --headless-check)...
set "QT_QPA_PLATFORM=offscreen"
python -c "import os, pathlib, subprocess; env={**os.environ, 'QT_QPA_PLATFORM':'offscreen'}; exes=['dist/hms-esuite-win64/hms-esuite.exe','dist/hms-esuite-win64/hms-edoc.exe','dist/hms-esuite-win64/hms-eshow.exe','dist/hms-esuite-win64/hms-email.exe','dist/hms-esuite-win64/hms-edata.exe','dist/hms-esuite-win64/hms-eprint.exe','dist/hms-esuite-win64/hms-enote.exe','dist/hms-esuite-win64/hms-epdf.exe','dist/hms-esuite-win64/ecell/hms-ecell.exe']; [((lambda p: (r1:=subprocess.run([str(p),'--version'],capture_output=True,text=True,env=env,timeout=30,check=True), r2:=subprocess.run([str(p),'--headless-check'],capture_output=True,text=True,env=env,timeout=30,check=True), print(p.name,'|',r1.stdout.strip(),'|',r2.stdout.strip())))(pathlib.Path(e))) for e in exes]"
if errorlevel 1 (
    popd
    exit /b 1
)

echo [5/6] Creating Portable ZIP bundle (dist\HMS-ESUITE-Portable-win64.zip)...
if exist "build\portable_stage" rmdir /s /q "build\portable_stage"
if exist "dist\HMS-ESUITE-Portable-win64.zip" del /f /q "dist\HMS-ESUITE-Portable-win64.zip"
python -c "import pathlib, shutil, zipfile; src = pathlib.Path('dist/hms-esuite-win64'); dst = pathlib.Path('build/portable_stage/HMS-ESUITE-Portable'); shutil.copytree(src, dst); (dst / '.portable').write_text('portable\n', encoding='utf-8'); (dst / 'ecell' / '.portable').write_text('portable\n', encoding='utf-8'); zf = zipfile.ZipFile('dist/HMS-ESUITE-Portable-win64.zip', 'w', compression=zipfile.ZIP_DEFLATED, compresslevel=6); [zf.write(p, p.relative_to('build/portable_stage')) for p in sorted(pathlib.Path('build/portable_stage').rglob('*')) if p.is_file()]; zf.close()"
if errorlevel 1 (
    popd
    exit /b 1
)

set "ISCC_EXE=C:\Program Files (x86)\Inno Setup 6\ISCC.exe"
if exist "%ISCC_EXE%" (
    echo [6/6] Compiling Windows Suite Installer via Inno Setup 6...
    "%ISCC_EXE%" !ISCC_SIGN! "scripts\suite_installer.iss"
    if errorlevel 1 (
        popd
        exit /b 1
    )
    if not exist "dist\HMS-ESUITE-Setup-win64.exe" (
        echo ERROR: dist\HMS-ESUITE-Setup-win64.exe missing
        popd
        exit /b 1
    )
    echo Packaging complete: dist\hms-esuite-win64\hms-esuite.exe, dist\HMS-ESUITE-Portable-win64.zip, dist\HMS-ESUITE-Setup-win64.exe
) else (
    echo NOTE: Inno Setup 6 ISCC.exe not found; skipped installer build.
)
popd
exit /b 0
