@echo off
cd /d "%~dp0varitambo_mobile_base\sync_api"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "api_mobile_service_v57.ps1" uninstall
pause
