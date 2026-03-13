@echo off
REM ==================================================
REM   AVVIO NEWTON  – estrazione e preparazione PDF
REM ==================================================

REM Vai nella cartella dove si trova questo .bat e Newton.py
cd /d "%~dp0"

echo.
echo ==========================================
echo   AVVIO NEWTON
echo   Cartella di lavoro: %CD%
echo ==========================================
echo.

REM Avvia lo script Python
python Newton.py

echo.
echo ------------------------------------------
echo Operazione completata.
echo Premi un tasto per chiudere...
pause >nul
