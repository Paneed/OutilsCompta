@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
    echo [X] Python n'est pas installe sur ce poste.
    echo     Installez Python 3.12 ou plus, puis relancez ce fichier.
    pause
    exit /b 1
)

echo [1/3] Installation / mise a jour des dependances de build...
python -m pip install --upgrade pip
if errorlevel 1 goto erreur
python -m pip install -r requirements.txt
if errorlevel 1 goto erreur

echo.
echo [2/3] Construction de l'executable Windows...
python -m PyInstaller Outil_Primes.spec --noconfirm --clean
if errorlevel 1 goto erreur

echo.
echo [3/3] Preparation des dossiers autour de l'executable...
if not exist "dist\sources" mkdir "dist\sources"
if not exist "dist\modele" mkdir "dist\modele"
if not exist "dist\sortie" mkdir "dist\sortie"
if exist "config.xlsx" copy /Y "config.xlsx" "dist\config.xlsx" >nul
if exist "README.md" copy /Y "README.md" "dist\README.md" >nul

echo.
echo [OK] Executable cree : dist\Outil_Primes.exe
echo      Vous pouvez copier le dossier dist complet sur le poste utilisateur.
echo.
pause
exit /b 0

:erreur
echo.
echo [X] La construction a echoue. Lisez le message d'erreur ci-dessus.
pause
exit /b 1
