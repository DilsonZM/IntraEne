@echo off
REM ============================================================
REM  Copia de seguridad local de la intranet (sin Git)
REM ------------------------------------------------------------
REM  Doble clic para crear una copia del CODIGO y conservar
REM  solo las ultimas 20. NO requiere Git ni instalar nada.
REM
REM  Variantes:
REM    snapshot.bat            copia del codigo (rapida, ~160 KB)
REM    snapshot.bat completo   copia completa (incluye lib e img)
REM    snapshot.bat list       ver las copias existentes
REM
REM  Para copias automaticas al guardar: vigilar-cambios.bat
REM ============================================================
setlocal EnableExtensions
cd /d "%~dp0.."

set "PS=powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0snapshots.ps1""
set "ACCION=snap"
set "EXTRA="

if /i "%~1"=="completo" set "EXTRA=-Completo"
if /i "%~1"=="list"     set "ACCION=list"

echo.
echo === Copias de seguridad de la intranet ===
echo Carpeta: %CD%\snapshots
echo.

if /i "%ACCION%"=="list" (
    %PS% list
) else (
    %PS% snap %EXTRA%
    if errorlevel 1 (
        echo.
        echo [ERROR] No se pudo crear la copia con PowerShell.
        echo         Verifica que PowerShell exista en este equipo.
    )
)

echo.
pause
endlocal
