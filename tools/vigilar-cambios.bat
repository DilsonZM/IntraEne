@echo off
REM ============================================================
REM  Copias automaticas al guardar (sin Git)
REM ------------------------------------------------------------
REM  Vigila js/, css/, pages/, data/ e index.html y crea una copia
REM  del codigo cuando detecta cambios (espera a que el editor
REM  termine de guardar). Conserva las ultimas 20 copias.
REM
REM  Deja esta ventana abierta mientras trabajas.
REM  Ctrl+C o cerrar la ventana para detener.
REM ============================================================
setlocal EnableExtensions
cd /d "%~dp0.."

title Copias automaticas - Intranet Energia
echo ============================================================
echo  Copias automaticas de la intranet
echo ============================================================
echo  Carpeta de copias : %CD%\snapshots
echo  Se conservan      : las ultimas 20
echo  Vigilando         : js, css, pages, data, index.html
echo  Detener           : Ctrl+C o cerrar esta ventana
echo ============================================================
echo.

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0snapshots.ps1" watch

if errorlevel 1 (
    echo.
    echo [ERROR] No se pudo iniciar la vigilancia.
    echo         Si PowerShell esta bloqueado en este equipo, crea las
    echo         copias manualmente con snapshot.bat antes de cada cambio.
    pause
)
endlocal
