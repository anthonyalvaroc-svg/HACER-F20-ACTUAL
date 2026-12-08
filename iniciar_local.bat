@echo off
title Generador F20 - Aterramiento
echo Instalando/verificando dependencias...
pip install -r requirements.txt
echo Iniciando aplicacion...
streamlit run app.py
pause
