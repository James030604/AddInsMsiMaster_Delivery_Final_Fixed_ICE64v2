@echo off
setlocal

if "%~1"=="" (
    echo Usage: Build-Product.cmd ProductId
    exit /b 1
)

set "PRODUCT_ID=%~1"
set "ROOT=%~dp0"
if "%ROOT:~-1%"=="\" set "ROOT=%ROOT:~0,-1%"

powershell -NoProfile -ExecutionPolicy Bypass -File "%ROOT%\Tools\Set-CurrentProduct.ps1" -ProjectRoot "%ROOT%" -ProductId "%PRODUCT_ID%"
if errorlevel 1 exit /b %errorlevel%

powershell -NoProfile -ExecutionPolicy Bypass -File "%ROOT%\Tools\Generate-WixArtifacts.ps1" -ProjectRoot "%ROOT%" -ProductId "%PRODUCT_ID%"
if errorlevel 1 exit /b %errorlevel%

set "MSBUILD_EXE="

where msbuild >nul 2>nul
if not errorlevel 1 (
    for /f "delims=" %%I in ('where msbuild') do (
        set "MSBUILD_EXE=%%I"
        goto :msbuild_found
    )
)

set "VSWHERE=%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe"
if exist "%VSWHERE%" (
    for /f "usebackq delims=" %%I in (`"%VSWHERE%" -latest -products * -requires Microsoft.Component.MSBuild -find MSBuild\**\Bin\MSBuild.exe`) do (
        set "MSBUILD_EXE=%%I"
        goto :msbuild_found
    )
)

if exist "%ProgramFiles%\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe" (
    set "MSBUILD_EXE=%ProgramFiles%\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe"
    goto :msbuild_found
)

if exist "%ProgramFiles(x86)%\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe" (
    set "MSBUILD_EXE=%ProgramFiles(x86)%\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe"
    goto :msbuild_found
)

if exist "%ProgramFiles%\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\MSBuild.exe" (
    set "MSBUILD_EXE=%ProgramFiles%\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\MSBuild.exe"
    goto :msbuild_found
)

if exist "%ProgramFiles(x86)%\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\MSBuild.exe" (
    set "MSBUILD_EXE=%ProgramFiles(x86)%\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\MSBuild.exe"
    goto :msbuild_found
)

if exist "%ProgramFiles%\Microsoft Visual Studio\2022\Enterprise\MSBuild\Current\Bin\MSBuild.exe" (
    set "MSBUILD_EXE=%ProgramFiles%\Microsoft Visual Studio\2022\Enterprise\MSBuild\Current\Bin\MSBuild.exe"
    goto :msbuild_found
)

if exist "%ProgramFiles(x86)%\Microsoft Visual Studio\2022\Enterprise\MSBuild\Current\Bin\MSBuild.exe" (
    set "MSBUILD_EXE=%ProgramFiles(x86)%\Microsoft Visual Studio\2022\Enterprise\MSBuild\Current\Bin\MSBuild.exe"
    goto :msbuild_found
)

echo ERROR: MSBuild.exe was not found.
echo Please install Visual Studio 2022 with MSBuild support.
exit /b 1

:msbuild_found
echo Using MSBuild:
echo %MSBUILD_EXE%
echo.

"%MSBUILD_EXE%" "%ROOT%\AddInsMsiMaster.wixproj" /p:Configuration=Release /p:Platform=x86 /t:Build
if errorlevel 1 exit /b %errorlevel%

echo.
echo Build succeeded.
echo MSI output should be under:
echo %ROOT%\bin\Release\
exit /b 0