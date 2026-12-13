@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul

rem ---------- invoerbestand: gesleept op dit bestand, anders oud-bestand.xlsx ----------
set "IN=%~1"
if "%IN%"=="" if exist "oud-bestand.xlsx" set "IN=oud-bestand.xlsx"
if "%IN%"=="" (
    echo ============================================================
    echo  GEEN INVOERBESTAND GEVONDEN
    echo ============================================================
    echo  Sleep het oude klantenbestand (.xlsx) op dit venster,
    echo  OF zet het in deze map met de naam: oud-bestand.xlsx
    echo ============================================================
    pause
    exit /b 1
)

rem ---------- output naast het invoerbestand ----------
if "%~1"=="" (
    set "OUT=oud-bestand-nieuw.xlsx"
) else (
    set "OUT=%~dp1%~n1-nieuw.xlsx"
)

rem ---------- python vinden ----------
set "PY="
for %%P in (py python python3) do (
    where %%P >nul 2>nul && ( set "PY=%%P" & goto :pyfound )
)
:pyfound
if "%PY%"=="py" set "PY=py -3"
if "%PY%"=="" (
    echo ============================================================
    echo  PYTHON NIET GEVONDEN
    echo ============================================================
    echo  Installeer Python 3 via python.org en vink "Add Python to PATH" aan.
    echo ============================================================
    pause
    exit /b 1
)

rem ---------- openpyxl installeren indien nodig ----------
%PY% -c "import openpyxl" >nul 2>nul
if errorlevel 1 (
    echo openpyxl wordt geinstalleerd...
    %PY% -m pip install --user -r requirements.txt
    if errorlevel 1 (
        echo ============================================================
        echo  INSTALLATIE VAN OPENPYXL MISLUKT
        echo  Voer handmatig uit: %PY% -m pip install --user -r requirements.txt
        echo ============================================================
        pause
        exit /b 1
    )
)

rem ---------- runnen ----------
echo Invoer:  "%IN%"
echo Uitvoer: "%OUT%"
echo.
%PY% main.py "%IN%" "%OUT%"
if errorlevel 1 (
    echo.
    echo ============================================================
    echo  ER IS IETS MISGEGAN - zie de melding hierboven.
    echo ============================================================
    pause
    exit /b 1
)

echo.
echo ============================================================
echo  KLAAR - het bestand wordt geopend.
echo  Vergeet niet: sla in Excel op als .xlsm NADAT je de VBA
echo  uit invoerknoppen.bas hebt geimporteerd (zie README).
echo ============================================================
start "" "%OUT%"
pause
