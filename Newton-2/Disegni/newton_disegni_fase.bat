@echo off
REM ===============================
REM NEWTON - AVVIO SCRIPT DISEGNI
REM ===============================

REM Vai nella cartella del batch
cd /d "%~dp0"

REM Nomi file/cartelle reali
set SCRIPT=newton_disegni_fase.py
set OUTDIR=output_disegni

REM Controlli base
if not exist "%SCRIPT%" (
    echo ERRORE: %SCRIPT% non trovato.
    pause
    exit /b 1
)

echo Avvio %SCRIPT%...
echo.

python "%SCRIPT%"

echo.
echo Script terminato.

REM Apri cartella output se esiste
if exist "%OUTDIR%" (
    explorer "%OUTDIR%"
)

pause
