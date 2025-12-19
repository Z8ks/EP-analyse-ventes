@echo off
title Analyse des Ventes - Lancement
color 0A
cls
echo.
echo ================================================
echo     ANALYSE DES VENTES - VERSION PORTABLE
echo ================================================
echo.

cd /d "%~dp0"

echo [Etape 1/3] Recherche de Python...
echo.

set PYTHON_EXE=..\..\python\WPy64-31700\python\python.exe

if exist "%PYTHON_EXE%" (
    echo Trouve: %PYTHON_EXE%
    goto :found
) else (
    echo ERREUR: Python introuvable!
    pause
    exit /b
)

:found
echo.
echo [Etape 2/3] Test de Python...
"%PYTHON_EXE%" --version
if errorlevel 1 (
    echo ERREUR: Python ne fonctionne pas
    pause
    exit /b
)

echo.
echo [Etape 3/3] Verification des bibliotheques...
"%PYTHON_EXE%" -c "import pandas" 2>nul
if errorlevel 1 (
    echo ERREUR: Bibliotheques manquantes!
    echo Installez: pip install -r requirements.txt
    pause
    exit /b
)

echo OK - Bibliotheques presentes
echo.
echo Lancement de l'analyse...
echo.

"%PYTHON_EXE%" analyse_ventes.py

echo.
echo ================================================
echo   ANALYSE TERMINEE!
echo ================================================
pause
