@echo off
cd /d "%~dp0"

where pythonw >nul 2>nul
if errorlevel 1 (
    echo [X] Python n'est pas installe sur ce poste.
    echo     Voir README.md - section Installation.
    pause
    exit /b 1
)

python -c "import openpyxl" 2>nul || python -m pip install openpyxl

start "" pythonw outil_primes\interface.py
