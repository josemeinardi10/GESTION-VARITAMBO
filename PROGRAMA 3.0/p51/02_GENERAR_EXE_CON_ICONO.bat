@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
    py -3 -m venv .venv
    if errorlevel 1 goto error
)
set "PY=.venv\Scripts\python.exe"
"%PY%" -m pip install --upgrade pip
if errorlevel 1 goto error
"%PY%" -m pip install -r requirements_compilacion_windows.txt
if errorlevel 1 goto error
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
"%PY%" -m PyInstaller --noconfirm --clean GestionVaritambo.spec
if errorlevel 1 goto error
echo.
echo EXE generado correctamente:
echo dist\GestionVaritambo\GestionVaritambo.exe
echo.
pause
exit /b 0
:error
echo.
echo ERROR: fallo la generacion del EXE.
echo Revisar la salida de esta ventana.
pause
exit /b 1
