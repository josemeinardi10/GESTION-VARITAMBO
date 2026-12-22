@echo off
setlocal
cd /d "%~dp0"
if exist "dist\GestionVaritambo" (
    explorer "dist\GestionVaritambo"
) else (
    echo Todavia no existe dist\GestionVaritambo
    pause
)
