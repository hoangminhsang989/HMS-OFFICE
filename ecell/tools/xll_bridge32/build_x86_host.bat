@echo off
setlocal
set "SCRIPT_DIR=%~dp0"
set "REPO_ROOT=%SCRIPT_DIR%..\.."
set "OUT_DIR=%REPO_ROOT%\hms_excel\bin"
if not exist "%OUT_DIR%" mkdir "%OUT_DIR%"

set "VSDEV="
set "VSWHERE=%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe"
if exist "%VSWHERE%" (
    for /f "usebackq delims=" %%I in (`"%VSWHERE%" -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath`) do (
        if exist "%%~I\Common7\Tools\VsDevCmd.bat" set "VSDEV=%%~I\Common7\Tools\VsDevCmd.bat"
    )
)
if not defined VSDEV if exist "C:\Program Files (x86)\Microsoft Visual Studio\18\BuildTools\Common7\Tools\VsDevCmd.bat" (
    set "VSDEV=C:\Program Files (x86)\Microsoft Visual Studio\18\BuildTools\Common7\Tools\VsDevCmd.bat"
)
if not defined VSDEV exit /b 1
call "%VSDEV%" -arch=x86 -host_arch=amd64 -no_logo
if errorlevel 1 exit /b 1

rc.exe /nologo /fo "%TEMP%\hms_xlcall32.res" "%SCRIPT_DIR%xlcall32.rc"
if errorlevel 1 exit /b 1

cl.exe /nologo /MT /O2 /W3 /guard:cf /LD "%SCRIPT_DIR%xlcall32_stub.c" /Fe:"%OUT_DIR%\xlcall32.dll" /Fo:"%TEMP%\hms_xlcall32.obj" /link "%TEMP%\hms_xlcall32.res" /DEF:"%SCRIPT_DIR%xlcall32.def" /IMPLIB:"%TEMP%\hms_xlcall32.lib" /GUARD:CF /DYNAMICBASE /NXCOMPAT /SAFESEH /DEBUG:NONE
if errorlevel 1 exit /b 1

rc.exe /nologo /i "%SCRIPT_DIR%." /fo "%TEMP%\hms_xll_host32.res" "%SCRIPT_DIR%hms_xll_host32.rc"
if errorlevel 1 exit /b 1

cl.exe /nologo /MT /O2 /W3 /guard:cf "%SCRIPT_DIR%hms_xll_host32.c" /Fe:"%OUT_DIR%\hms_xll_host32.exe" /Fo:"%TEMP%\hms_xll_host32.obj" /link "%TEMP%\hms_xll_host32.res" /GUARD:CF /DYNAMICBASE /NXCOMPAT /SAFESEH /DEBUG:NONE
if errorlevel 1 exit /b 1

echo Built %OUT_DIR%\xlcall32.dll and %OUT_DIR%\hms_xll_host32.exe successfully.
