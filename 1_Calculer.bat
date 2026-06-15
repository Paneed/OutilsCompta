@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
    echo [X] Python n'est pas installe sur ce poste.
    echo     Voir README.md - section Installation.
    pause
    exit /b 1
)

python -c "import openpyxl" 2>nul || python -m pip install openpyxl

python outil_primes\etape1_calculer.py
echo.
pause
