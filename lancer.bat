@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Demarrage de l'interface Analyseur KoboCollect...
echo Laissez cette fenetre ouverte, puis ouvrez votre navigateur si besoin.
python -m streamlit run app.py
pause
