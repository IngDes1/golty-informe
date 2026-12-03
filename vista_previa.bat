@echo off
chcp 65001 >nul
REM ================================================================
REM  Vista previa local - Golty
REM  Lee los Excel de "datos" y crea vista_previa.html (se abre solo).
REM  Requisito: Python 3 instalado (python.org) con la opcion "Add to PATH".
REM ================================================================
cd /d "%~dp0"
python -m pip install --quiet -r scripts\requirements.txt
python scripts\generar_datos.py --vista-previa || (pause & exit /b 1)
start "" "vista_previa.html"
