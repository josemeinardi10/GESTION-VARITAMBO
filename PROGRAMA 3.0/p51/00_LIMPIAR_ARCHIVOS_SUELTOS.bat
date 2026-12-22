@echo off
setlocal
cd /d "%~dp0"

echo Este script borra archivos sueltos de prueba/backup que ya no hacen falta:
echo   - *.bak, *.orig, *.test (versiones viejas, ahora las guarda git)
echo   - test_touch.txt, test_write.txt, tmp_testfile (restos de pruebas)
echo.
echo IMPORTANTE: si todavia no corriste 00_INICIALIZAR_GIT.bat, hacelo primero
echo asi estos archivos quedan guardados en el historial antes de borrarlos.
echo.
set /p CONFIRMAR="Escribi SI para continuar: "
if /i not "%CONFIRMAR%"=="SI" (
    echo Cancelado.
    pause
    exit /b 0
)

del /q *.bak 2>nul
del /q *.orig 2>nul
del /q *.test 2>nul
del /q test_touch.txt 2>nul
del /q test_write.txt 2>nul
del /q tmp_testfile 2>nul

echo.
echo Listo.
pause
