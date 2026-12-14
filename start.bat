@echo off
setlocal EnableExtensions
title Excel-klantenbestand omzetten
cd /d "%~dp0"

rem ---------- invoerbestand ----------
set "IN=%~1"
if "%IN%"=="" if exist "oud-bestand.xlsx" set "IN=oud-bestand.xlsx"
if "%IN%"=="" set "FOUT=GEEN INVOERBESTAND GEVONDEN - sleep een .xlsx op dit venster of zet oud-bestand.xlsx in deze map." & goto :einde

if "%~1"=="" (set "OUT=oud-bestand-nieuw.xlsx") else (set "OUT=%~dp1%~n1-nieuw.xlsx")

rem ---------- python vinden en testen ----------
set "PY="
py -3 -c "import sys" >nul 2>nul && set "PY=py -3"
if "%PY%"=="" python -c "import sys" >nul 2>nul && set "PY=python"
if "%PY%"=="" python3 -c "import sys" >nul 2>nul && set "PY=python3"
if "%PY%"=="" set "FOUT=PYTHON NIET GEVONDEN OF NIET WERKEND - installeer Python 3 via python.org met 'Add Python to PATH'." & goto :einde
echo Python: %PY%

rem ---------- openpyxl ----------
%PY% -c "import openpyxl" >nul 2>nul
if errorlevel 1 (
    echo openpyxl wordt geinstalleerd...
    %PY% -m pip install --user -r requirements.txt >nul 2>nul
    %PY% -c "import openpyxl" >nul 2>nul
    if errorlevel 1 set "FOUT=OPENPYXL INSTALLATIE MISLUKT - voer handmatig uit: %PY% -m pip install --user -r requirements.txt" & goto :einde
)

rem ---------- run ----------
echo.
echo Invoer:  "%IN%"
echo Uitvoer: "%OUT%"
echo.
%PY% main.py "%IN%" "%OUT%"
if errorlevel 1 set "FOUT=ER IS IETS MISGEGAN - zie de melding hierboven." & goto :einde

echo.
echo ============================================================
echo  KLAAR - het bestand wordt geopend.
echo  Sla in Excel op als .xlsm NADAT je de VBA uit invoerknoppen.bas hebt geimporteerd.
echo ============================================================
start "" "%OUT%"
set "FOUT="

:einde
echo.
if not "%FOUT%"=="" (
    echo ============================================================
    echo  %FOUT%
    echo ============================================================
)
echo Druk op een toets om te sluiten...
pause >nul
