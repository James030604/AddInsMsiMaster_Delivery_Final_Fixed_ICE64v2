@echo off
setlocal
if "%~1"=="" ( echo Usage: Generate-WixArtifacts.cmd ProductId & exit /b 1 )
set "ROOT=%~dp0"
if "%ROOT:~-1%"=="\" set "ROOT=%ROOT:~0,-1%"
powershell -NoProfile -ExecutionPolicy Bypass -File "%ROOT%\Tools\Generate-WixArtifacts.ps1" -ProjectRoot "%ROOT%" -ProductId "%~1"