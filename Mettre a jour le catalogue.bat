@echo off
chcp 65001 >nul
title Mise a jour du catalogue de films
cd /d "%~dp0"
echo.
echo  Mise a jour du catalogue de films
echo  Enregistrez d'abord votre liste dans Excel et branchez
echo  les disques dont le contenu a change.
echo.
pause
python construire.py --publier
echo.
pause
