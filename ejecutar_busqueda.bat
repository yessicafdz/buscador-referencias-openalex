@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Iniciando busqueda de referencias...
echo.
where py >nul 2>nul
if %errorlevel%==0 (
    py -3 buscar_referencias.py %*
) else (
    python buscar_referencias.py %*
)
echo.
pause
