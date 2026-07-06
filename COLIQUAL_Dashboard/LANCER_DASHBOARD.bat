@echo off
chcp 65001 > nul
echo.
echo  ================================================
echo   COLIQUAL - Generation du Dashboard Qualite
echo  ================================================
echo.

REM Dossier reseau source (fixe - fonctionne meme si le BAT est lance depuis un dossier local)
set NETDIR=\\192.168.1.191\partage\app\COLIQUAL\COLIQUAL_Dashboard\

REM Dossier temporaire local (execution rapide)
set TMPDIR=%TEMP%\coliqual_run

if exist "%TMPDIR%" rmdir /s /q "%TMPDIR%"
mkdir "%TMPDIR%"

REM Copie locale des fichiers necessaires
copy /y "%NETDIR%generer_dashboard.ps1" "%TMPDIR%\generer_dashboard.ps1" > nul
copy /y "%NETDIR%vercel_config.json"    "%TMPDIR%\vercel_config.json"    > nul

REM Execution locale (pas de lenteur reseau)
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -ExecutionPolicy Bypass -NoProfile -File "%TMPDIR%\generer_dashboard.ps1"

REM Copie du HTML genere vers le dossier reseau
if exist "%TMPDIR%\index.html" copy /y "%TMPDIR%\index.html" "%NETDIR%index.html" > nul

REM Nettoyage
rmdir /s /q "%TMPDIR%"

if %errorlevel% neq 0 (
    echo.
    echo  ERREUR lors de la generation.
    pause
)
