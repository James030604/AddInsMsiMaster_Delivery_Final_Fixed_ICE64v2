@echo off
setlocal
if "%~1"=="" ( echo Usage: Set-CurrentProduct.cmd ProductId & exit /b 1 )
set "ROOT=%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%ROOT%Tools\Set-CurrentProduct.ps1" -ProjectRoot "%ROOT%" -ProductId "%~1"
