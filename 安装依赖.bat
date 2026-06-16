@echo off
setlocal
chcp 65001 >nul
set "PROJECT_ROOT=%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%PROJECT_ROOT%scripts\install_deps.ps1"
endlocal
