@echo off
title Maruti DMS Daily Automation
cd /d "%~dp0"

where py >nul 2>nul
if %errorlevel%==0 (
    set PYCMD=py
) else (
    set PYCMD=python
)

echo ========================================================
echo   Maruti DMS Daily Automation
echo   1 = Process CSVs in DMS_Downloads_Today
echo   2 = Fix all 7 ETC PivotTables + clean Source Wise
echo   3 = Fix all + export Boss Values-Only copies
echo ========================================================
set /p CHOICE="Enter choice (1/2/3) [default 1]: "
if "%CHOICE%"=="" set CHOICE=1

if "%CHOICE%"=="1" %PYCMD% dms_automation.py
if "%CHOICE%"=="2" %PYCMD% dms_automation.py --fix-existing
if "%CHOICE%"=="3" %PYCMD% dms_automation.py --fix-existing --values-only

echo.
pause

