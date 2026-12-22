@echo off
setlocal
cd /d "%~dp0"
if not exist "dist\GestionVaritambo\GestionVaritambo.exe" (
    echo No existe dist\GestionVaritambo\GestionVaritambo.exe
    echo Primero ejecuta 02_GENERAR_EXE_CON_ICONO.bat
    pause
    exit /b 1
)
start "" "dist\GestionVaritambo\GestionVaritambo.exe"
