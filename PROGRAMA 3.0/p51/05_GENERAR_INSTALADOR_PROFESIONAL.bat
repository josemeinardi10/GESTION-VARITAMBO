@echo off
setlocal
cd /d "%~dp0"

echo ============================================================
echo  GENERAR INSTALADOR PROFESIONAL - GESTION VARITAMBO
echo ============================================================
echo.

if not exist "dist\GestionVaritambo\GestionVaritambo.exe" (
    echo ERROR: No se encontro dist\GestionVaritambo\GestionVaritambo.exe
    echo.
    echo Primero genera el EXE ejecutando:
    echo   02_GENERAR_EXE_CON_ICONO.bat
    echo.
    pause
    exit /b 1
)

set "ISCC="
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"

if "%ISCC%"=="" (
    echo ERROR: No se encontro Inno Setup 6 instalado.
    echo.
    echo Instala Inno Setup 6 y despues volve a ejecutar este archivo.
    echo Tambien podes abrir manualmente GestionVaritambo_Instalador.iss desde Inno Setup.
    echo.
    pause
    exit /b 1
)

if exist "INSTALADOR_GENERADO" rmdir /s /q "INSTALADOR_GENERADO"
mkdir "INSTALADOR_GENERADO" >nul 2>nul

"%ISCC%" "GestionVaritambo_Instalador.iss"
if errorlevel 1 goto error

echo.
echo INSTALADOR GENERADO CORRECTAMENTE:
echo   INSTALADOR_GENERADO\Instalador_GestionVaritambo_V119VD2.exe
echo.
pause
exit /b 0

:error
echo.
echo ERROR: fallo la generacion del instalador.
echo Revisar la salida de esta ventana.
pause
exit /b 1
