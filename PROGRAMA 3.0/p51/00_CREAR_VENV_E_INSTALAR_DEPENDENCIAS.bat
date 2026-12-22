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
echo.
echo Dependencias instaladas correctamente.
pause
exit /b 0
:error
echo.
echo ERROR: no se pudieron instalar las dependencias.
pause
exit /b 1
