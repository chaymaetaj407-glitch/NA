@echo off
cd /d "%~dp0"
echo ============================================
echo   Annuaire Dynamique - Demarrage
echo ============================================
echo.
echo [1/2] Regeneration des donnees depuis Excel...
python generer.py
echo.
echo [2/2] Demarrage du serveur (INSEE + nettoyage + appli)...
start "" "http://localhost:7000/"
python app.py
