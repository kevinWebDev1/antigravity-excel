@echo off
set PYTHON=..\..\venv\Scripts\python.exe
echo Running update_sector_data...
%PYTHON% update_sector_data.py
if errorlevel 1 exit /b 1

echo Running apply_exact_format...
%PYTHON% apply_exact_format.py
if errorlevel 1 exit /b 1

echo Running add_sector_sums...
%PYTHON% add_sector_sums.py
if errorlevel 1 exit /b 1

echo Running calc_gtotal...
%PYTHON% calc_gtotal.py
if errorlevel 1 exit /b 1

echo Running add_grand_total...
%PYTHON% add_grand_total.py
if errorlevel 1 exit /b 1

echo ALL DONE!
