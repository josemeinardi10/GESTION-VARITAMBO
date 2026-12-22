@echo off
setlocal
cd /d "%~dp0"

where git >nul 2>nul
if errorlevel 1 (
    echo No se encontro "git" instalado o no esta en el PATH.
    echo Descargalo de https://git-scm.com/download/win e instalalo primero.
    pause
    exit /b 1
)

if exist ".git" (
    echo Esta carpeta ya tiene un repositorio git iniciado. No hago nada.
    pause
    exit /b 0
)

echo Iniciando repositorio git en esta carpeta...
git init
git add .
git commit -m "Primera version versionada de Gestion Varitambo"

echo.
echo Listo. A partir de ahora, cada vez que quieras guardar un punto
echo de restauracion despues de hacer cambios, corre:
echo.
echo     git add .
echo     git commit -m "descripcion breve del cambio"
echo.
echo Para volver a una version anterior si algo se rompe, pedile ayuda
echo a Claude mostrandole "git log" para ver el historial.
echo.
pause
