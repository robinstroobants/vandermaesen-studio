@echo off
chcp 65001 >nul
cd /d "%~dp0"
title VDM Prijslijst Studio

where py >nul 2>&1
if %errorlevel%==0 (
    py -3 app.py
    goto :done
)

where python >nul 2>&1
if %errorlevel%==0 (
    python app.py
    goto :done
)

where python3 >nul 2>&1
if %errorlevel%==0 (
    python3 app.py
    goto :done
)

echo.
echo ================================================================
echo  Python is nog niet geinstalleerd op deze HP EliteBook.
echo  Open de Microsoft Store, zoek "Python 3.12" en klik Installeren.
echo  Daarna kan je dit bestand gewoon opnieuw dubbelklikken!
echo ================================================================
echo.

:done
pause
